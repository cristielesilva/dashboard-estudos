"""
Dashboard de Estudos · PMPE (Soldado e Oficial), PCPE (Agente e Escrivão) e Polícia Penal de PE
Rodar (dentro da pasta):  streamlit run app.py

Fontes de dados (mesma pasta deste arquivo):
- "CRONOGRAMA PMPE.xlsx": progresso, questões e plano. Toda edição feita no app é gravada nela.
- "cronograma - MATÉRIAS.xlsx": ciclo de estudos (aba Ciclo) usado no Plano de hoje (só leitura).
- pasta "base_estudos": resumos e flashcards (.md, um arquivo por matéria) e suas anotações.
"""
import base64
import hashlib
import html
import datetime as dt
import json
import re
from urllib.parse import quote_plus
import shutil
from pathlib import Path
from zoneinfo import ZoneInfo

import pandas as pd
import requests
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
import streamlit.components.v1 as components
from openpyxl import load_workbook

# ───────────────────────── Configuração ─────────────────────────
BASE = Path(__file__).parent
ARQ = BASE / "CRONOGRAMA PMPE.xlsx"
ARQ_FASES = BASE / "cronograma - MATÉRIAS.xlsx"
PASTA_BACKUP = BASE / "backup"
PASTA_ESTUDOS = BASE / "base_estudos"
ARQ_ANOTACOES = PASTA_ESTUDOS / "anotacoes.json"
ARQ_BANCA = PASTA_ESTUDOS / "analise_banca.md"
PASTA_MATERIAIS = BASE / "materiais"  # PDFs baixados do curso: ficam só no computador (fora do GitHub)
PASTA_CURSO = Path.home() / "Documents" / "PC-PE"  # pasta do curso, organizada por matéria
ARQ_MAPA = PASTA_ESTUDOS / "materiais_mapa.json"  # tópico -> PDFs da PASTA_CURSO
ARQ_VIDEOS = PASTA_ESTUDOS / "videos.json"  # tópico -> videoaulas do YouTube
ARQ_LEGATUS = PASTA_ESTUDOS / "legatus.json"  # curso Legatus: módulos, aulas (links da Kiwify) e PDFs
ARQ_PODCAST = PASTA_ESTUDOS / "podcasts" / "roteiros.txt"  # roteiros do podcast (Ana e Léo), por tópico
ARQ_CONCURSOS = PASTA_ESTUDOS / "concursos.json"  # PCPE e Polícia Penal: cargos, datas, pesos e tópicos
ARQ_PROGRESSO = PASTA_ESTUDOS / "progresso_extra.json"  # progresso dos tópicos que não estão na planilha da PMPE
PERFIL_BANCA = ("Múltipla escolha com 5 alternativas e só uma correta. O erro não desconta ponto, então nunca deixe "
                "em branco. Cobra muito a letra da lei, conceitos diretos e \"de acordo com o texto\". Leia todas as alternativas.")
ABA_REGISTRO = "Registro_Estudos"
ABA_CONFIG = "Config_App"
ABA_PLANO = "Plano_Diario"
ABA_DASH = "Dashboard_Estratégico"
ABA_QUESTOES = "Registro_Questoes"
LINHA_INICIAL = 5  # 1ª linha de tópicos (cabeçalho na linha 4)

# Visual claro "Guia de Estudos" (modelo enviado pela Chris em 02/12/2026): azul-claro, branco e azul-marinho
VINHO, VINHO_CLARO, ROSE, PRETO, TEXTO, APAGADO = "#2F5C8A", "#7FA9D6", "#1F3550", "#EAF2FA", "#26394F", "#6B7C93"
CARD, BORDA = "#FFFFFF", "#D9E3EE"
CICLO_INICIO = dt.date(2026, 12, 3)

# Colunas da planilha (posição 1 = coluna A)
COLUNAS = {
    "Cód": 1, "Cargos": 2, "Tópico": 3, "Fase": 4,
    "Data Planejada": 5, "Data Estudada": 6,
    "R1 (24h)": 7, "R2 (7d)": 8, "R3 (15d)": 9, "R4 (30d)": 10,
    "Nº Questões": 11, "% Acerto": 12, "Status": 13, "Observações": 14,
}
COLS_DATA = ["Data Planejada", "Data Estudada"]
REVISOES = [("R1 (24h)", 1), ("R2 (7d)", 7), ("R3 (15d)", 15), ("R4 (30d)", 30)]
STATUS = ["Não Iniciado", "Em Andamento", "Concluído", "Revisado"]
OPC_REV = ["Pendente", "Feito", "N/A"]
FEITO = {"Concluído", "Revisado"}

# Cada matéria (aba da planilha) tem nome curto, cor e marcador
MATERIAS = {
    "Língua_Portuguesa": ("Português & Redação", "#E0B84A", "🟡"),
    "Raciocínio_e_Estatística": ("Raciocínio & Estatística", "#4FA3E0", "🔵"),
    "Informática": ("Informática", "#5DBB63", "🟢"),
    "Direito_Constitucional": ("Dir. Constitucional", "#E05A5A", "🔴"),
    "Direitos_Humanos": ("Direitos Humanos", "#F28DB2", "🌸"),
    "Legislação_Extravagante": ("Legislação Extravagante", "#F08A3C", "🟠"),
    "História_de_Pernambuco": ("História de PE", "#A47551", "🟤"),
    "Direito_Administrativo": ("Dir. Administrativo", "#A66CD1", "🟣"),
    "Direito_Penal_e_Processual": ("Dir. Penal & Proc. Penal", "#C0392B", "🔺"),
    "Direito_Militar": ("Direito Militar", "#7FD1C7", "🎖️"),
    "Língua_Estrangeira": ("Inglês / Espanhol", "#D9D9D9", "⚪"),
    "Legislação_Estadual": ("Legislação Estadual", "#3E9A6B", "🟩"),
    "Contabilidade_Geral": ("Contabilidade", "#5B86B8", "🧮"),
    "Arquivologia": ("Arquivologia", "#B08968", "🗂️"),
    "Execução_Penal": ("Execução Penal", "#6D597A", "🔐"),
    "Ética_no_Serviço_Público": ("Ética no Serviço Público", "#2A9D8F", "⚖️"),
}
# Peso de cada matéria nas duas provas (nº de questões). Serve para dividir a meta de questões da semana.
QUESTOES_PROVA = {
    "Língua_Portuguesa": (10, 10), "Raciocínio_e_Estatística": (10, 10), "Informática": (10, 5),
    "Direito_Constitucional": (10, 5), "Direitos_Humanos": (5, 10), "Legislação_Extravagante": (5, 5),
    "História_de_Pernambuco": (10, 0), "Direito_Administrativo": (0, 5), "Direito_Penal_e_Processual": (0, 10),
    "Direito_Militar": (0, 10), "Língua_Estrangeira": (0, 5),
}
# Disciplina e assunto como aparecem nos filtros do QConcursos e do TecConcursos
DISCIPLINA_SITE = {
    "Língua_Portuguesa": "Língua Portuguesa", "Raciocínio_e_Estatística": "Raciocínio Lógico", "Informática": "Noções de Informática",
    "Direito_Constitucional": "Direito Constitucional", "Direitos_Humanos": "Direitos Humanos",
    "Legislação_Extravagante": "Legislação Penal Especial", "História_de_Pernambuco": "História de Pernambuco",
    "Direito_Administrativo": "Direito Administrativo", "Direito_Penal_e_Processual": "Direito Penal",
    "Direito_Militar": "Direito Penal Militar", "Língua_Estrangeira": "Inglês",
    "Legislação_Estadual": "Legislação Estadual de Pernambuco", "Contabilidade_Geral": "Contabilidade Geral",
    "Arquivologia": "Arquivologia", "Execução_Penal": "Direito Penal - Execução Penal", "Ética_no_Serviço_Público": "Ética na Administração Pública",
}

CARGOS = ["Soldado", "Oficial"]
PROVA = dt.date(2027, 2, 21)
CONCURSOS = {
    "Soldado": {"nome": "PMPE · Soldado (QPMG)", "cargos": ["Soldado"], "icone": "🪖", "prova": PROVA,
                "banca": "Instituto AOCP", "turno": "manhã",
                "matriz": "60 questões (Português 10 · História de PE 10 · Raciocínio 10 · Informática 10 · "
                          "Constitucional 10 · DH e Legislação 10) + redação de 40 pontos"},
    "Oficial": {"nome": "PMPE · Oficial (2º Tenente QOPM)", "cargos": ["Oficial"], "icone": "⭐", "prova": PROVA,
                "banca": "Instituto AOCP", "turno": "tarde",
                "matriz": "70 questões (Português 10 · Língua Estrangeira 5 · Raciocínio 5 · Estatística 5 · Informática 5 · "
                          "Constitucional 5 · Administrativo 5 · Penal 5 · Proc. Penal 5 · Direitos e Garantias 10 · "
                          "Penal Militar 5 · Proc. Penal Militar 5) + redação de 30 pontos"},
}
CARGOS_PMPE, CONCURSOS_PMPE = CARGOS, CONCURSOS  # a planilha é sempre lida e gravada com os cargos da PMPE
# Próximas etapas do concurso (edital 001/2026 e retificações). Confira sempre no site da banca.
ETAPAS = [
    (dt.date(2026, 12, 4), "Deferimento das inscrições"),
    (dt.date(2027, 2, 2), "Local e horário da prova"),
    (dt.date(2027, 2, 21), "Prova objetiva + redação"),
    (dt.date(2027, 3, 25), "Resultado preliminar da objetiva"),
    (dt.date(2027, 4, 26), "Resultado preliminar da redação"),
    (dt.date(2027, 6, 25), "Exames médicos (até 29/06)"),
    (dt.date(2027, 7, 23), "TAF (até 01/08)"),
    (dt.date(2027, 8, 29), "Avaliação psicológica"),
]

BANCA, BANCA_NOME = "AOCP", "Instituto AOCP"
MINIMO = "Para não ser eliminada: 30% em cada bloco e no total, sem zerar disciplina."
TXT_TAF, DATA_TAF = "Prova feita! Agora o foco é o TAF: barra, salto, natação 50 m, abdominal e corrida de 2.400 m.", dt.date(2027, 7, 22)

st.set_page_config(page_title="Guia de Estudos", page_icon="📘", layout="wide")

# ───────────────────────── Estilo claro (Guia de Estudos) ─────────────────────────
st.markdown(f"""
<style>
@import url('https://fonts.googleapis.com/css2?family=Source+Serif+4:opsz,wght@8..60,400;8..60,500;8..60,600&family=Manrope:wght@400;500;600;700&display=swap');
html, body, [class*="css"], .stMarkdown, p, label, button, input, textarea {{ font-family: 'Manrope', sans-serif; }}
.stApp {{ background: {PRETO}; color: {TEXTO}; }}
[data-testid="stHeader"] {{ background: transparent; }}
h1, h2, h3, h4 {{ font-family: 'Source Serif 4', Georgia, serif !important; color: {ROSE} !important; font-weight: 500 !important; }}
.block-container {{ padding-top: 2rem; max-width: 1380px; }}
.sobre {{ color: {APAGADO}; font-size: .72rem; font-weight: 700; letter-spacing: 1.6px; text-transform: uppercase; }}
.titulo {{ font-family: 'Source Serif 4', Georgia, serif; font-size: 2.5rem; font-weight: 500; color: {ROSE}; line-height: 1.15; margin: 2px 0; }}
.titulo span {{ color: {ROSE}; }}
.sub {{ color: {APAGADO}; font-size: .9rem; margin-top: 2px; }}
.sub b {{ color: {ROSE}; }}
.linha {{ border-top: 1px solid {BORDA}; margin: 18px 0 16px; }}
.edital-rot {{ font-weight: 700; font-size: .85rem; color: {ROSE}; }}
.bigpct {{ font-family: 'Source Serif 4', Georgia, serif; font-size: 4.3rem; line-height: 1; color: {ROSE}; }}
.edital-lin {{ display: flex; justify-content: space-between; align-items: flex-end; }}
.edital-lin small {{ color: {APAGADO}; font-size: .82rem; }}
.barra2 {{ height: 8px; background: #E3ECF5; border-radius: 4px; display: flex; overflow: hidden; margin-top: 10px; }}
.stats {{ display: grid; grid-template-columns: repeat(3, 1fr); border-top: 1px solid {BORDA}; border-bottom: 1px solid {BORDA}; margin: 16px 0 18px; }}
.stats > div {{ display: flex; gap: 12px; padding: 14px 12px; align-items: flex-start; }}
.stats > div + div {{ border-left: 1px solid {BORDA}; }}
.stats .ico {{ font-size: 1.35rem; color: {ROSE}; line-height: 1.2; }}
.stats b {{ display: block; font-size: 1.35rem; color: {ROSE}; }}
.stats small {{ color: {APAGADO}; font-size: .78rem; }}
.card {{ background: {CARD}; border: 1px solid {BORDA}; border-radius: 14px; padding: 18px 20px; margin-bottom: 16px; }}
.card .ch {{ font-family: 'Source Serif 4', Georgia, serif; color: {ROSE}; margin: 0 0 12px; font-size: 1.2rem; display: flex; justify-content: space-between; align-items: baseline; gap: 10px; }}
.card .ch a, a.lnk {{ white-space: nowrap; font-family: 'Manrope', sans-serif; font-size: .8rem; font-weight: 700; color: {VINHO}; text-decoration: none; }}
.card p {{ color: {APAGADO}; font-size: .86rem; margin: 0; }}
.semana {{ display: grid; grid-template-columns: repeat(7, 1fr); gap: 6px; text-align: center; }}
.semana a {{ text-decoration: none; color: {ROSE}; border-radius: 10px; padding: 8px 0 6px; display: block; }}
.semana a.hoje {{ background: #DCEAF7; }}
.semana small {{ display: block; font-size: .62rem; font-weight: 700; letter-spacing: 1px; color: {APAGADO}; }}
.semana b {{ display: block; font-family: 'Source Serif 4', Georgia, serif; font-size: 1.15rem; font-weight: 500; }}
.semana i {{ font-style: normal; font-size: .65rem; color: #9AABBF; }}
.marco {{ display: flex; justify-content: space-between; align-items: center; padding: 9px 0; border-top: 1px solid {BORDA}; font-size: .86rem; }}
.marco .lab::before {{ content: "•"; color: {VINHO}; margin-right: 12px; }}
.marco b {{ font-size: .85rem; white-space: nowrap; margin-left: 10px; }}
.badge {{ white-space: nowrap; background: #FDF1CF; color: #8A6A12; font-size: .6rem; font-weight: 800; letter-spacing: .8px; border-radius: 999px; padding: 2px 8px; margin-left: 6px; text-transform: uppercase; }}
.plano-cab {{ display: flex; justify-content: space-between; align-items: baseline; margin-bottom: 4px; }}
.plano-cab span:first-child {{ font-family: 'Source Serif 4', Georgia, serif; font-size: 1.45rem; color: {ROSE}; }}
.plano-cab small {{ color: {APAGADO}; font-size: .8rem; }}
.it b {{ color: {ROSE}; font-size: .92rem; }}
.it small {{ display: block; color: {APAGADO}; font-size: .8rem; margin-top: 1px; }}
.tag {{ text-align: right; color: {APAGADO}; font-size: .76rem; padding-top: 2px; }}
.st-key-plano, .st-key-cartao {{ background: {CARD}; border: 1px solid {BORDA}; border-radius: 14px; padding: 18px 20px 14px; }}
.st-key-plano [data-testid="stHorizontalBlock"] {{ border-left: 2px solid #E3ECF5; margin-left: 8px; padding-left: 4px; }}
.st-key-plano [data-testid="stCheckbox"] {{ margin-left: -16px; }}
[data-testid="stCheckbox"] label > span + div {{ border-radius: 50% !important; width: 18px; height: 18px; }}
.kpi {{ background: {CARD}; border: 1px solid {BORDA}; border-radius: 14px; padding: 16px 18px; height: 100%; }}
.kpi .topo {{ display: flex; align-items: center; gap: 10px; }}
.kpi .ic {{ width: 32px; height: 32px; border-radius: 9px; display: flex; align-items: center; justify-content: center; font-size: 1rem; }}
.kpi .rot {{ color: {APAGADO}; font-size: .78rem; font-weight: 600; }}
.kpi .val {{ color: {ROSE}; font-family: 'Source Serif 4', Georgia, serif; font-size: 1.9rem; line-height: 1.2; margin-top: 8px; }}
.kpi .det {{ color: {APAGADO}; font-size: .8rem; }}
.barra {{ height: 6px; background: #E3ECF5; border-radius: 6px; margin-top: 10px; overflow: hidden; }}
.barra > div {{ height: 100%; border-radius: 6px; }}
.card-tit {{ color: {ROSE}; font-family: 'Source Serif 4', Georgia, serif; font-size: 1.2rem; margin: 8px 0 8px; }}
.chip {{ display: inline-block; border: 1px solid {BORDA}; border-radius: 999px; padding: 3px 11px; margin: 4px 6px 0 0;
  color: {TEXTO}; font-size: .8rem; background: {CARD}; }}
.chip b {{ color: {VINHO}; }}
.mat-dia {{ background: {CARD}; border: 1px solid {BORDA}; border-left: 4px solid {VINHO}; border-radius: 10px;
  padding: 8px 12px; margin: 10px 0 4px; color: {ROSE}; display: flex; justify-content: space-between; }}
.mat-dia span {{ color: {APAGADO}; font-size: .8rem; }}
.dia {{ background: {CARD}; border: 1px solid {BORDA}; border-radius: 12px; padding: 10px 10px; min-height: 150px; font-size: .78rem; }}
.dia.hoje {{ border: 2px solid {VINHO}; }}
.dia .n {{ font-family: 'Source Serif 4', Georgia, serif; font-size: 1.2rem; color: {ROSE}; }}
.dia .m {{ border-left: 3px solid; padding-left: 6px; margin-top: 6px; color: {TEXTO}; line-height: 1.25; }}
.dia .m small {{ color: {APAGADO}; display: block; }}
.cal {{ display: grid; grid-template-columns: repeat(7, 1fr); gap: 6px; }}
.cal .cab {{ text-align: center; font-size: .66rem; font-weight: 700; letter-spacing: 1px; color: {APAGADO}; }}
.cal .d {{ background: {CARD}; border: 1px solid {BORDA}; border-radius: 10px; min-height: 92px; padding: 6px 7px; font-size: .7rem; }}
.cal .d.fora {{ opacity: .35; }}
.cal .d.hoje {{ border: 2px solid {VINHO}; }}
.cal .d.prova {{ background: #FDF1CF; }}
.cal .d b {{ font-family: 'Source Serif 4', Georgia, serif; font-size: .95rem; color: {ROSE}; }}
.cal .d div {{ white-space: nowrap; overflow: hidden; text-overflow: ellipsis; color: {TEXTO}; }}
.resumo {{ background: {CARD}; border: 1px solid {BORDA}; border-radius: 14px; padding: 18px 22px; color: {TEXTO}; line-height: 1.6; }}
.flash {{ background: {CARD}; border: 1px solid {BORDA}; border-radius: 16px;
  padding: 34px 28px; text-align: center; font-size: 1.15rem; color: {TEXTO}; min-height: 150px; }}
.flash small {{ display:block; color: {APAGADO}; font-size: .72rem; letter-spacing: 1.4px; text-transform: uppercase; margin-bottom: 12px; }}
.degrau {{ display: flex; gap: 8px; flex-wrap: wrap; margin: 6px 0 14px; }}
.degrau span {{ background: {CARD}; border: 1px solid {BORDA}; border-radius: 10px; padding: 6px 10px; font-size: .8rem; color: {ROSE}; }}
[data-testid="stPlotlyChart"] {{ background: {CARD}; border: 1px solid {BORDA}; border-radius: 14px; padding: 6px; }}
.stButton > button, .stFormSubmitButton > button, .stLinkButton > a, .stDownloadButton > button {{ border: 1px solid {BORDA}; color: {ROSE}; background: {CARD}; border-radius: 10px; font-weight: 600; }}
.stButton > button:hover, .stFormSubmitButton > button:hover, .stLinkButton > a:hover {{ border-color: {VINHO}; color: {VINHO}; }}
.stButton > button[kind="primary"] {{ background: #253A55; color: #fff; border-color: #253A55; }}
.stButton > button[kind="primary"]:hover {{ background: #1B2C42; color: #fff; }}
.stButton > button[kind="tertiary"] {{ border: none; background: transparent; color: {VINHO}; font-weight: 700; font-size: .8rem; padding: 0; min-height: 0; }}
[data-testid="stSidebar"] {{ background: #FFFFFF; border-right: 1px solid {BORDA}; }}
[data-testid="stSidebar"] .stButton > button {{ border: none; background: transparent; justify-content: flex-start; text-align: left;
  color: {ROSE}; font-weight: 500; padding: 4px 10px; min-height: 34px; }}
[data-testid="stSidebar"] .stButton > button > div {{ justify-content: flex-start; width: 100%; }}
[data-testid="stSidebar"] .stButton > button p {{ text-align: left; }}
[data-testid="stSidebar"] .stButton > button[kind="primary"] {{ background: #E3EEF9; color: {ROSE}; font-weight: 700; }}
[data-testid="stSidebar"] .stButton > button:hover {{ background: #F1F6FC; color: {ROSE}; }}
[data-testid="stSidebar"] [data-testid="stExpander"] {{ border: none; background: transparent; }}
[data-testid="stSidebar"] [data-testid="stExpander"] details {{ border: none !important; background: transparent !important; }}
[data-testid="stSidebar"] [data-testid="stExpander"] summary {{ background: transparent !important; border: none !important; }}
[data-testid="stSidebar"] [data-testid="stExpander"] summary:hover {{ background: #F1F6FC !important; }}
[data-testid="stSidebar"] [data-testid="stExpander"] summary {{ padding: 6px 10px; font-weight: 500; color: {ROSE}; }}
[data-testid="stSidebar"] [data-testid="stExpander"] [data-testid="stExpanderDetails"] {{ padding: 0 0 4px 22px; }}
[data-testid="stSidebar"] [data-testid="stVerticalBlock"] {{ gap: .15rem; }}
.marca {{ font-family: 'Source Serif 4', Georgia, serif; font-size: 1.55rem; color: {ROSE}; margin: 0 0 14px 4px; }}
.marca small {{ display: block; font-family: 'Manrope', sans-serif; font-size: .66rem; letter-spacing: 1.5px; color: {APAGADO}; font-weight: 700; margin-top: 4px; }}
[data-testid="stExpander"] {{ border: 1px solid {BORDA}; border-radius: 12px; background: {CARD}; }}
hr {{ border-color: {BORDA} !important; }}
</style>
""", unsafe_allow_html=True)


# ───────────────────────── Funções auxiliares ─────────────────────────
def vazio(v):
    if v is None:
        return True
    if isinstance(v, str):
        return v.strip() == ""
    try:
        return bool(pd.isna(v))
    except (TypeError, ValueError):
        return False


def para_data(v):
    if vazio(v):
        return None
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if isinstance(v, (int, float)):  # número serial do Excel
        return dt.date(1899, 12, 30) + dt.timedelta(days=int(v))
    txt = str(v).strip()[:10]
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y"):
        try:
            return dt.datetime.strptime(txt, fmt).date()
        except ValueError:
            pass
    return None


def para_num(v):
    if vazio(v):
        return 0.0
    try:
        return float(str(v).replace("%", "").replace(",", "."))
    except ValueError:
        return 0.0


def acerto_fracao(v):
    """Aceita 0,8 / 80 / '80%' e devolve 0.8."""
    n = para_num(v)
    if isinstance(v, str) and "%" in v:
        n = n / 100
    elif n > 1:
        n = n / 100
    return max(0.0, min(1.0, n))


def cargos_do_topico(txt):
    """'PMPE Soldado / Oficial' -> {Soldado, Oficial}. Texto sem cargo vale para os dois."""
    t = str(txt or "").lower()
    achados = {c for c in CARGOS_PMPE if c.lower()[:4] in t}
    return achados or set(CARGOS_PMPE)


def info_materia(aba):
    if aba in MATERIAS:
        return MATERIAS[aba]
    extras = ["#7FD1C7", "#C9A0DC", "#F5B7B1", "#AED6F1"]
    return (aba.replace("_", " "), extras[sum(map(ord, aba)) % len(extras)], "⚫")


def abas_de_materia(wb):
    """Toda aba com 'Cód' em A4 é tratada como matéria (novas abas entram sozinhas)."""
    return [ws.title for ws in wb.worksheets if str(ws.cell(4, 1).value or "").strip() == "Cód"]


# ───────────────────────── Leitura ─────────────────────────
@st.cache_data(show_spinner=False)
def carregar(_mtime):
    wb = load_workbook(ARQ, data_only=True)
    linhas = []
    for aba in abas_de_materia(wb):
        ws = wb[aba]
        nome, cor, emoji = info_materia(aba)
        for r in range(LINHA_INICIAL, ws.max_row + 1):
            cod = ws.cell(r, 1).value
            if vazio(cod):
                continue
            reg = {"id": f"{aba}|{r}", "aba": aba, "linha": r,
                   "Matéria": f"{emoji} {nome}", "MatériaNome": nome, "Cor": cor}
            for col, idx in COLUNAS.items():
                reg[col] = ws.cell(r, idx).value
            reg["Cód"] = str(reg["Cód"]).strip()
            reg["Data Planejada"] = para_data(reg["Data Planejada"])
            reg["Data Estudada"] = para_data(reg["Data Estudada"])
            reg["Nº Questões"] = int(para_num(reg["Nº Questões"]))
            reg["% Acerto"] = round(acerto_fracao(reg["% Acerto"]) * 100, 1)
            reg["Status"] = reg["Status"] if reg["Status"] in STATUS else "Não Iniciado"
            for c, _ in REVISOES:
                reg[c] = reg[c] if reg[c] in OPC_REV else "Pendente"
            reg["Observações"] = "" if vazio(reg["Observações"]) else str(reg["Observações"])
            cs = cargos_do_topico(reg["Cargos"])
            for c in CARGOS_PMPE:
                reg[c] = c in cs
            for k, conc in CONCURSOS_PMPE.items():
                reg[k] = any(c in cs for c in conc["cargos"])
            linhas.append(reg)
    topicos = pd.DataFrame(linhas).set_index("id")

    registros = pd.DataFrame(columns=["Data", "Matéria", "Cód", "Minutos", "Tipo"])
    if ABA_REGISTRO in wb.sheetnames:
        ws = wb[ABA_REGISTRO]
        dados = [r for r in ws.iter_rows(min_row=2, values_only=True) if r and not vazio(r[0])]
        if dados:
            registros = pd.DataFrame([list(r[:5]) + [None] * (5 - len(r[:5])) for r in dados],
                                     columns=registros.columns)
            registros["Data"] = registros["Data"].map(para_data)
            registros["Minutos"] = registros["Minutos"].map(para_num)
            registros = registros.dropna(subset=["Data"])

    questoes = pd.DataFrame(columns=["Data", "Matéria", "Cód", "Questões", "Acertos", "Fonte"])
    if ABA_QUESTOES in wb.sheetnames:
        dados = [r for r in wb[ABA_QUESTOES].iter_rows(min_row=2, values_only=True) if r and not vazio(r[0])]
        if dados:
            questoes = pd.DataFrame([list(r[:6]) + [None] * (6 - len(r[:6])) for r in dados], columns=questoes.columns)
            questoes["Data"] = questoes["Data"].map(para_data)
            questoes["Questões"] = questoes["Questões"].map(para_num)
            questoes["Acertos"] = questoes["Acertos"].map(para_num)
            questoes = questoes.dropna(subset=["Data"])

    plano_feito = {}
    if ABA_PLANO in wb.sheetnames:
        for d, item, feito in wb[ABA_PLANO].iter_rows(min_row=2, max_col=3, values_only=True):
            if para_data(d) and item:
                plano_feito[(para_data(d), str(item))] = bool(feito)

    config = {"meta": 27.0, "inicio": None, "meta_q": 30}
    if ABA_CONFIG in wb.sheetnames:
        for chave, valor in wb[ABA_CONFIG].iter_rows(min_row=1, max_col=2, values_only=True):
            if chave == "Meta semanal (h)":
                config["meta"] = para_num(valor) or 27.0
            elif chave == "Início do plano":
                config["inicio"] = para_data(valor)
            elif chave == "Meta de questões por dia":
                config["meta_q"] = int(para_num(valor)) or 30
    if config["inicio"] is None:
        datas = list(registros["Data"]) + [d for d in topicos["Data Estudada"] if d]
        config["inicio"] = min(datas) if datas else dt.date.today()
    return topicos, registros, questoes, plano_feito, config


@st.cache_data(show_spinner=False)
def carregar_ciclo(_mtime):
    """Lê a aba 'Ciclo' de 'cronograma - MATÉRIAS.xlsx': {data: [linhas do dia, na ordem]}."""
    if not ARQ_FASES.exists():
        return {}
    try:
        ws = load_workbook(ARQ_FASES, data_only=True)["Ciclo"]
    except Exception:
        return {}
    linhas = list(ws.iter_rows(values_only=True))
    cab = [str(c or "") for c in linhas[0]]
    ciclo = {}
    for row in linhas[1:]:
        r = dict(zip(cab, row))
        d = para_data(r.get("Data"))
        if not d:
            continue
        r["Cód"] = str(r.get("Cód") or "").strip()
        r["Revisar antes"] = str(r.get("Revisar antes") or "").strip()
        r["Tópico novo"] = str(r.get("Tópico novo") or "")
        r["Meta de Questões"] = int(para_num(r.get("Meta de Questões")) or 10)
        ciclo.setdefault(d, []).append(r)
    for d in ciclo:
        ciclo[d].sort(key=lambda r: r.get("Ordem") or 0)
    return ciclo


@st.cache_data(show_spinner=False)
def carregar_base(_assinatura):
    """Lê base_estudos/*.md. Formato: '## CÓD', '### Resumo', '### Flashcards' com linhas 'P:' e 'R:'."""
    base = {}
    for arq in sorted(PASTA_ESTUDOS.glob("*.md")):
        if arq.name == ARQ_BANCA.name:
            continue
        texto = arq.read_text(encoding="utf-8")
        for bloco in re.split(r"^## ", texto, flags=re.M)[1:]:
            cod, _, corpo = bloco.partition("\n")
            resumo, _, cartas = corpo.partition("### Flashcards")
            resumo = re.sub(r"^### Resumo\s*", "", resumo.strip()).strip()
            flash = re.findall(r"^\s*-?\s*P:\s*(.+?)\s*\n\s*R:\s*(.+?)\s*$", cartas, flags=re.M)
            base[cod.strip()] = {"resumo": resumo, "flashcards": flash}
    return base


@st.cache_data(show_spinner=False)
def carregar_banca(_mtime):
    """Lê base_estudos/analise_banca.md: '## CÓD' + linhas 'Palavras-chave:' e 'AOCP:'."""
    if not ARQ_BANCA.exists():
        return {}
    dados = {}
    for bloco in re.split(r"^## ", ARQ_BANCA.read_text(encoding="utf-8"), flags=re.M)[1:]:
        cod, _, corpo = bloco.partition("\n")
        item = {"palavras": [], "AOCP": ""}
        for linha in corpo.splitlines():
            chave, sep, valor = linha.partition(":")
            if not sep:
                continue
            if chave.strip() == "Palavras-chave":
                item["palavras"] = [p.strip() for p in valor.split(";") if p.strip()]
            elif chave.strip() == "AOCP":
                item[chave.strip()] = valor.strip()
        dados[cod.strip()] = item
    return dados


def pontos_do_resumo(resumo):
    """Cada tópico (linha com '-') do resumo vira um ponto para anotar."""
    return [l.strip()[2:].strip() for l in resumo.splitlines() if l.strip().startswith("- ")]


def ler_anotacoes():
    try:
        return json.loads(ARQ_ANOTACOES.read_text(encoding="utf-8"))
    except (FileNotFoundError, json.JSONDecodeError):
        return {}


# ───────────────────────── Sincronização com o GitHub (versão online) ─────────────────────────
# Online (Streamlit Cloud) os arquivos do servidor são apagados quando o app reinicia. Por isso, se houver
# um token em Secrets ([github] token = "..."), a planilha e as anotações são lidas e gravadas no branch
# "dados" do repositório. Sem token (no computador), nada disso acontece.
def limpar_token(bruto):
    """Tira espaços, quebras de linha, aspas e prefixos ("Bearer ", "token ") colados junto com a chave."""
    t = str(bruto or "").strip().strip('"').strip("'").strip()
    for prefixo in ("bearer ", "token "):
        if t.lower().startswith(prefixo):
            t = t[len(prefixo):].strip()
    return "".join(t.split())


def config_github():
    try:
        cfg = st.secrets["github"]
        token = limpar_token(cfg["token"])
        if not token:
            return None
        return {"token": token, "repo": cfg.get("repo", "cristielesilva/dashboard-estudos"),
                "branch": cfg.get("branch", "dados")}
    except Exception:
        return None


def _api(cfg, metodo, caminho, **kw):
    cab = {"Authorization": f"Bearer {cfg['token']}", "Accept": "application/vnd.github+json"}
    cab.update(kw.pop("headers", {}))
    url = f"https://api.github.com/repos/{cfg['repo']}" + (f"/{caminho}" if caminho else "")
    return requests.request(metodo, url,
                            headers=cab, timeout=20, **kw)


class ErroGitHub(Exception):
    pass


def _garantir_branch(cfg):
    repo = _api(cfg, "GET", "")
    if repo.status_code == 401:
        raise ErroGitHub(
            "O GitHub recusou a chave (código 401): o token está errado, venceu ou foi apagado. "
            "Gere um token novo no GitHub e cole em Settings > Secrets no lugar do antigo.")
    if repo.status_code in (403, 404):
        raise ErroGitHub(
            f"O GitHub aceitou a chave, mas ela não abre o repositório {cfg['repo']} "
            f"(código {repo.status_code}). Ao criar o token, escolha esse repositório e dê a permissão "
            "Contents em Read and write.")
    if _api(cfg, "GET", f"branches/{cfg['branch']}").status_code == 200:
        return
    padrao = repo.json().get("default_branch", "main")
    ref = _api(cfg, "GET", f"git/ref/heads/{padrao}")
    criar = None
    if ref.status_code == 200:
        criar = _api(cfg, "POST", "git/refs",
                     json={"ref": f"refs/heads/{cfg['branch']}", "sha": ref.json()["object"]["sha"]})
    if criar is None or criar.status_code not in (201, 422):
        raise ErroGitHub(
            f"Não consegui criar o branch \"{cfg['branch']}\" no GitHub. Verifique se o token tem a "
            "permissão Contents em Read and write.")


def baixar_do_github():
    """Traz a versão mais recente dos dados. Se o token for trocado em Secrets, tenta de novo na hora."""
    cfg = config_github()
    if not cfg:
        return None
    chave = hashlib.sha256(cfg["token"].encode()).hexdigest()
    return _baixar_do_github(chave)


@st.cache_resource(show_spinner="Carregando seus dados salvos...")
def _baixar_do_github(chave_token):
    """Roda uma vez por token quando o servidor liga."""
    cfg = config_github()
    try:
        _garantir_branch(cfg)
    except (ErroGitHub, requests.RequestException) as erro:
        return str(erro)
    for arq in (ARQ, ARQ_ANOTACOES, ARQ_PROGRESSO):
        rel = arq.relative_to(BASE).as_posix()
        r = _api(cfg, "GET", f"contents/{rel}", params={"ref": cfg["branch"]},
                 headers={"Accept": "application/vnd.github.raw"})
        if r.status_code == 200:
            arq.parent.mkdir(exist_ok=True)
            arq.write_bytes(r.content)
    return None


def enviar_ao_github(arq):
    cfg = config_github()
    if not cfg:
        return
    rel = arq.relative_to(BASE).as_posix()
    try:
        atual = _api(cfg, "GET", f"contents/{rel}", params={"ref": cfg["branch"]})
        corpo = {"message": f"Atualiza {arq.name} pelo dashboard", "branch": cfg["branch"],
                 "content": base64.b64encode(arq.read_bytes()).decode()}
        if atual.status_code == 200:
            corpo["sha"] = atual.json()["sha"]
        r = _api(cfg, "PUT", f"contents/{rel}", json=corpo)
        r.raise_for_status()
    except Exception as erro:
        st.warning(f"Salvo no app, mas não consegui enviar ao GitHub ({erro}). Confira o token em Secrets.")


# ───────────────────────── Gravação ─────────────────────────
def fazer_backup():
    if st.session_state.get("backup_feito"):
        return
    PASTA_BACKUP.mkdir(exist_ok=True)
    carimbo = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
    shutil.copy2(ARQ, PASTA_BACKUP / f"{ARQ.stem}_{carimbo}.xlsx")
    for velho in sorted(PASTA_BACKUP.glob(f"{ARQ.stem}_*.xlsx"))[:-10]:  # guarda os 10 últimos
        velho.unlink(missing_ok=True)
    st.session_state.backup_feito = True


def atualizar_dashboard(wb):
    """Atualiza a coluna '% Concluído' da aba Dashboard_Estratégico."""
    if ABA_DASH not in wb.sheetnames:
        return
    total = {c: 0 for c in CARGOS_PMPE}
    feitos = {c: 0 for c in CARGOS_PMPE}
    for aba in abas_de_materia(wb):
        ws = wb[aba]
        for r in range(LINHA_INICIAL, ws.max_row + 1):
            if vazio(ws.cell(r, 1).value):
                continue
            ok = ws.cell(r, COLUNAS["Status"]).value in FEITO
            for c in cargos_do_topico(ws.cell(r, COLUNAS["Cargos"]).value):
                total[c] += 1
                feitos[c] += ok
    ws = wb[ABA_DASH]
    for r in range(1, ws.max_row + 1):
        nome = str(ws.cell(r, 1).value or "")
        for c in CARGOS_PMPE:
            if nome.startswith("PMPE -") and c.lower() in nome.lower() and total[c]:
                cel = ws.cell(r, 8)
                cel.value = feitos[c] / total[c]
                cel.number_format = "0.0%"


def ler_progresso():
    try:
        return json.loads(ARQ_PROGRESSO.read_text(encoding="utf-8"))
    except (FileNotFoundError, json.JSONDecodeError):
        return {}


def salvar_progresso(alteracoes):
    """Grava o progresso dos tópicos da PCPE e da Polícia Penal que não existem na planilha da PMPE."""
    todos = ler_progresso()
    for ident, col, valor in alteracoes:
        if hasattr(valor, "isoformat"):
            valor = valor.isoformat()[:10]
        elif hasattr(valor, "item"):
            valor = valor.item()
        todos.setdefault(ident.split("|", 1)[1], {})[col] = valor
    ARQ_PROGRESSO.write_text(json.dumps(todos, ensure_ascii=False, indent=1), encoding="utf-8")
    enviar_ao_github(ARQ_PROGRESSO)


def salvar(alteracoes=(), novos_registros=(), config=None, plano=None, novas_questoes=()):
    """alteracoes: lista de (id, coluna, valor). Grava tudo de uma vez na planilha original."""
    alteracoes = list(alteracoes)
    extras = [x for x in alteracoes if x[0].startswith("EXTRA|")]
    alteracoes = [x for x in alteracoes if not x[0].startswith("EXTRA|")]
    if extras:
        salvar_progresso(extras)
        if not (alteracoes or novos_registros or config or plano or novas_questoes):
            st.session_state.versao = st.session_state.get("versao", 0) + 1
            st.session_state.ultimo_salvo = dt.datetime.now().strftime("%H:%M:%S")
            return True
    try:
        fazer_backup()
        wb = load_workbook(ARQ)
        for ident, col, valor in alteracoes:
            aba, linha = ident.rsplit("|", 1)
            cel = wb[aba].cell(int(linha), COLUNAS[col])
            if col in COLS_DATA:
                cel.value = valor
                if valor:
                    cel.number_format = "DD/MM/YYYY"
            elif col == "% Acerto":
                cel.value = round((valor or 0) / 100, 4)
                cel.number_format = "0.0%"
            elif col == "Nº Questões":
                cel.value = int(valor or 0)
            else:
                cel.value = valor
        if novos_registros:
            if ABA_REGISTRO not in wb.sheetnames:
                wb.create_sheet(ABA_REGISTRO).append(["Data", "Matéria", "Cód", "Minutos", "Tipo"])
            ws = wb[ABA_REGISTRO]
            for reg in novos_registros:
                ws.append(reg)
                ws.cell(ws.max_row, 1).number_format = "DD/MM/YYYY"
        if novas_questoes:
            if ABA_QUESTOES not in wb.sheetnames:
                wb.create_sheet(ABA_QUESTOES).append(["Data", "Matéria", "Cód", "Questões", "Acertos", "Fonte"])
            ws = wb[ABA_QUESTOES]
            for reg in novas_questoes:
                ws.append(reg)
                ws.cell(ws.max_row, 1).number_format = "DD/MM/YYYY"
        if plano:
            data, item, feito = plano
            if ABA_PLANO not in wb.sheetnames:
                wb.create_sheet(ABA_PLANO).append(["Data", "Item do plano", "Feito"])
            ws = wb[ABA_PLANO]
            for r in range(2, ws.max_row + 1):
                if para_data(ws.cell(r, 1).value) == data and ws.cell(r, 2).value == item:
                    ws.cell(r, 3).value = feito
                    break
            else:
                ws.append([data, item, feito])
                ws.cell(ws.max_row, 1).number_format = "DD/MM/YYYY"
        if config:
            if ABA_CONFIG in wb.sheetnames:
                del wb[ABA_CONFIG]
            ws = wb.create_sheet(ABA_CONFIG)
            ws.append(["Meta semanal (h)", config["meta"]])
            ws.append(["Início do plano", config["inicio"]])
            ws.cell(2, 2).number_format = "DD/MM/YYYY"
            ws.append(["Meta de questões por dia", config.get("meta_q", 30)])
        atualizar_dashboard(wb)
        wb.save(ARQ)
        enviar_ao_github(ARQ)
    except PermissionError:
        st.error("⚠️ Não consegui salvar: a planilha está aberta no Excel. Feche o arquivo e repita a alteração.")
        return False
    st.cache_data.clear()
    st.session_state.versao = st.session_state.get("versao", 0) + 1
    st.session_state.ultimo_salvo = dt.datetime.now().strftime("%H:%M:%S")
    return True


def salvar_anotacao(cod, texto=None, links=None, pdfs=None):
    """Grava só os campos informados, mantendo os demais."""
    PASTA_ESTUDOS.mkdir(exist_ok=True)
    todas = ler_anotacoes()
    nota = todas.get(cod, {})
    for campo, valor in (("texto", texto), ("links", links), ("pdfs", pdfs)):
        if valor is not None:
            nota[campo] = valor
    nota["atualizado"] = dt.date.today().isoformat()
    todas[cod] = nota
    ARQ_ANOTACOES.write_text(json.dumps(todas, ensure_ascii=False, indent=2), encoding="utf-8")
    enviar_ao_github(ARQ_ANOTACOES)


# ───────────────────────── Componentes visuais ─────────────────────────
def kpi(rotulo, valor, detalhe="", progresso=None, icone="📊", cor="#8B5CF6"):
    barra = ""
    if progresso is not None:
        p = max(0, min(100, progresso))
        barra = f'<div class="barra"><div style="width:{p:.0f}%;background:{cor}"></div></div>'
    st.markdown(f'<div class="kpi"><div class="topo"><div class="ic" style="background:{cor}26;color:{cor}">{icone}</div>'
                f'<div class="rot">{rotulo}</div></div><div class="val">{valor}</div>'
                f'<div class="det">{detalhe}</div>{barra}</div>', unsafe_allow_html=True)


def estilo(fig, altura=330, titulo=None):
    fig.update_layout(template="plotly_white", paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
                      font=dict(color=TEXTO, family="Manrope"), height=altura, showlegend=False,
                      margin=dict(l=10, r=20, t=50 if titulo else 10, b=10),
                      title=dict(text=titulo, font=dict(color=ROSE, size=16, family="Source Serif 4, Georgia, serif")))
    fig.update_xaxes(gridcolor="#E3ECF5", zerolinecolor="#E3ECF5")
    fig.update_yaxes(gridcolor="#E3ECF5", zerolinecolor="#E3ECF5")
    return fig


def cores(df):
    return dict(zip(df["Matéria"], df["Cor"]))


def taxa_acerto(df):
    q = df["Nº Questões"].sum()
    return (df["Nº Questões"] * df["% Acerto"]).sum() / q if q else 0.0


def fmt_p(p):
    return f"{p:.1f}%".replace(".", ",")


def fmt_h(h):
    return f"{h:,.1f}".replace(",", "X").replace(".", ",").replace("X", ".") + " h"


def avisar(msg, icone):
    """Guarda o aviso para mostrar depois do recarregamento da página."""
    st.session_state.aviso = (msg, icone)


def ir(pagina, **extra):
    st.session_state.pagina = pagina
    st.session_state.update(extra)


def resumo_materias(df):
    g = df.groupby(["Matéria", "Cor"], sort=False).agg(
        total=("Status", "size"), feitos=("Status", lambda s: s.isin(FEITO).sum()),
        questoes=("Nº Questões", "sum")).reset_index()
    g["% Concluído"] = (g["feitos"] / g["total"] * 100).round(1)
    g["% Acerto"] = [round(taxa_acerto(df[df["Matéria"] == m]), 1) for m in g["Matéria"]]
    return g


def revisoes_pendentes(df, ate):
    linhas = []
    for ident, r in df.iterrows():
        base = r["Data Estudada"]
        if not base:
            continue
        for col, dias in REVISOES:
            if r[col] == "Pendente":
                venc = base + dt.timedelta(days=dias)
                if venc <= ate:
                    linhas.append({"id": ident, "Coluna": col, "Matéria": r["Matéria"], "Cód": r["Cód"],
                                   "Tópico": r["Tópico"], "Revisão": col, "Vence em": venc,
                                   "Atraso (dias)": (dt.date.today() - venc).days})
    return pd.DataFrame(linhas)


# ───────────────────────── Tabela editável (salva automaticamente) ─────────────────────────
ORDEM = ["Status", "Matéria", "Cód", "Tópico", "Data Estudada", "Nº Questões", "% Acerto",
         "R1 (24h)", "R2 (7d)", "R3 (15d)", "R4 (30d)", "Data Planejada", "Cargos", "Observações"]
EDITAVEIS = ["Status", "Data Estudada", "Nº Questões", "% Acerto", "R1 (24h)", "R2 (7d)",
             "R3 (15d)", "R4 (30d)", "Data Planejada", "Observações"]


def normalizar(col, v):
    if col in COLS_DATA:
        return para_data(v)
    if col == "Nº Questões":
        return int(para_num(v))
    if col == "% Acerto":
        return round(max(0.0, min(100.0, para_num(v))), 1)
    return "" if vazio(v) else str(v)


def tabela_editavel(df, chave):
    vis = df[ORDEM].copy()
    for c in COLS_DATA:
        vis[c] = pd.to_datetime(vis[c])
    cfg = {
        "Status": st.column_config.SelectboxColumn("Status", options=STATUS, required=True, width="small"),
        "Matéria": st.column_config.TextColumn("Matéria", width="medium"),
        "Cód": st.column_config.TextColumn("Cód", width="small"),
        "Tópico": st.column_config.TextColumn("Tópico", width="large"),
        "Data Estudada": st.column_config.DateColumn("Estudado em", format="DD/MM/YYYY"),
        "Data Planejada": st.column_config.DateColumn("Planejado p/", format="DD/MM/YYYY"),
        "Nº Questões": st.column_config.NumberColumn("Questões", min_value=0, step=1),
        "% Acerto": st.column_config.NumberColumn("% Acerto", min_value=0, max_value=100, step=1, format="%.0f%%"),
        "Cargos": st.column_config.TextColumn("Cargos", width="small"),
        "Observações": st.column_config.TextColumn("Observações", width="medium"),
        **{c: st.column_config.SelectboxColumn(c, options=OPC_REV, width="small") for c, _ in REVISOES},
    }
    editado = st.data_editor(
        vis, key=f"{chave}_v{st.session_state.get('versao', 0)}", column_config=cfg, hide_index=True,
        width="stretch", height=min(38 * len(vis) + 40, 620),
        disabled=[c for c in ORDEM if c not in EDITAVEIS])

    alteracoes = []
    for ident in vis.index:
        for col in EDITAVEIS:
            antes, depois = normalizar(col, df.at[ident, col]), normalizar(col, editado.at[ident, col])
            if antes != depois:
                alteracoes.append((ident, col, depois))
                # Concluiu e não marcou a data? Preenche com hoje para as revisões começarem a contar.
                if col == "Status" and depois in FEITO and not df.at[ident, "Data Estudada"] \
                        and not normalizar("Data Estudada", editado.at[ident, "Data Estudada"]):
                    alteracoes.append((ident, "Data Estudada", dt.date.today()))
    if alteracoes and salvar(alteracoes):
        avisar(f"Salvo na planilha ✓ ({len(alteracoes)} alteração(ões))", "💾")
        st.rerun()


# ───────────────────────── Pomodoro (HTML/JS) ─────────────────────────
POMODORO_HTML = f"""
<div id="p" style="font-family:Inter,sans-serif;color:{TEXTO};text-align:center;padding:4px">
  <div style="display:flex;gap:8px;justify-content:center;margin-bottom:8px">
    <button class="m" data-m="25">Foco 25</button><button class="m" data-m="5">Pausa 5</button><button class="m" data-m="15">Pausa 15</button>
  </div>
  <svg width="200" height="200" viewBox="0 0 230 230">
    <circle cx="115" cy="115" r="100" stroke="#2a1218" stroke-width="12" fill="none"/>
    <circle id="arc" cx="115" cy="115" r="100" stroke="{VINHO_CLARO}" stroke-width="12" fill="none" stroke-linecap="round"
      transform="rotate(-90 115 115)" stroke-dasharray="628.3" stroke-dashoffset="0"/>
    <text id="t" x="115" y="125" text-anchor="middle" font-size="46" fill="{ROSE}" font-family="Playfair Display,serif">25:00</text>
    <text id="lbl" x="115" y="155" text-anchor="middle" font-size="13" fill="{APAGADO}">FOCO</text>
  </svg>
  <div style="display:flex;gap:10px;justify-content:center;margin-top:6px">
    <button id="go" class="b">▶ Iniciar</button><button id="rs" class="b">↺ Zerar</button>
  </div>
  <div id="msg" style="margin-top:8px;font-size:.85rem;color:{APAGADO}">Ciclos de foco nesta sessão: 0</div>
</div>
<style>
 button{{background:transparent;border:1px solid {VINHO};color:{ROSE};border-radius:10px;padding:6px 14px;cursor:pointer;font-size:.9rem}}
 button:hover,button.on{{background:{VINHO};color:#fff}}
</style>
<script>
const K='pomodoro_v1', C=628.3;
let s={{modo:25,rest:1500,rodando:false,fim:null,ciclos:0}}, ctx=null;
try{{const x=JSON.parse(localStorage.getItem(K)); if(x) s=x;}}catch(e){{}}
const $=id=>document.getElementById(id);
function grava(){{try{{localStorage.setItem(K,JSON.stringify(s));}}catch(e){{}}}}
function bip(){{try{{ctx=ctx||new AudioContext();[0,0.35,0.7].forEach(d=>{{const o=ctx.createOscillator(),g=ctx.createGain();
 o.frequency.value=880;o.connect(g);g.connect(ctx.destination);g.gain.setValueAtTime(.25,ctx.currentTime+d);
 g.gain.exponentialRampToValueAtTime(.001,ctx.currentTime+d+.3);o.start(ctx.currentTime+d);o.stop(ctx.currentTime+d+.3);}});}}catch(e){{}}}}
function modo(m){{s.modo=m;s.rest=m*60;s.rodando=false;s.fim=null;grava();desenha();}}
function desenha(){{
  const m=Math.floor(s.rest/60),sg=Math.floor(s.rest%60);
  $('t').textContent=String(m).padStart(2,'0')+':'+String(sg).padStart(2,'0');
  $('arc').style.strokeDashoffset=C*(1-s.rest/(s.modo*60));
  $('lbl').textContent=s.modo==25?'FOCO':'PAUSA';
  $('go').textContent=s.rodando?'❚❚ Pausar':'▶ Iniciar';
  document.querySelectorAll('.m').forEach(b=>b.classList.toggle('on',+b.dataset.m==s.modo));
  $('msg').textContent='Ciclos de foco nesta sessão: '+s.ciclos;
}}
setInterval(()=>{{ if(!s.rodando) return;
  s.rest=Math.max(0,(s.fim-Date.now())/1000);
  if(s.rest<=0){{ s.rodando=false; bip();
    if(s.modo==25){{s.ciclos++; const longa=s.ciclos%4==0; s.modo=longa?15:5; s.rest=s.modo*60;
      $('msg').textContent='Pomodoro concluído! Registre abaixo.';}}
    else {{ s.modo=25; s.rest=1500; }}
    grava(); desenha(); return; }}
  desenha(); }}, 250);
$('go').onclick=()=>{{ try{{ctx=ctx||new AudioContext();}}catch(e){{}}
  if(s.rodando){{s.rodando=false;}} else {{s.rodando=true;s.fim=Date.now()+s.rest*1000;}} grava();desenha(); }};
$('rs').onclick=()=>modo(s.modo);
document.querySelectorAll('.m').forEach(b=>b.onclick=()=>modo(+b.dataset.m));
desenha();
</script>
"""


def pomodoro():
    if hasattr(st, "iframe"):
        st.iframe(POMODORO_HTML, height=320)
    else:
        components.html(POMODORO_HTML, height=320)


def registrar_estudo(topicos, chave, cod_fixo=None):
    """Botões para lançar um pomodoro (25 min) ou minutos avulsos numa matéria/tópico."""
    if cod_fixo:
        linha = topicos[topicos["Cód"] == cod_fixo].iloc[0]
        nome_mat, cod, ident = linha["MatériaNome"], cod_fixo, topicos.index[topicos["Cód"] == cod_fixo][0]
    else:
        mats = list(dict.fromkeys(topicos["Matéria"]))
        mat = st.selectbox("Matéria estudada", mats, key=f"{chave}_mat")
        sub = topicos[topicos["Matéria"] == mat]
        opcoes = ["— sem tópico específico —"] + [f"{r['Cód']} · {str(r['Tópico'])[:60]}" for _, r in sub.iterrows()]
        top = st.selectbox("Tópico", opcoes, key=f"{chave}_top")
        nome_mat = sub["MatériaNome"].iloc[0]
        cod = "" if top.startswith("—") else top.split(" · ")[0]
        ident = sub.index[sub["Cód"] == cod][0] if cod else None
    b1, b2, b3 = st.columns([1.4, .8, 1])
    reg_pomo = b1.button("✅ Pomodoro 25 min", key=f"{chave}_pomo", width="stretch")
    minutos = b2.number_input("min", 5, 600, 60, 5, key=f"{chave}_min", label_visibility="collapsed")
    reg_man = b3.button(f"➕ {minutos} min", key=f"{chave}_man", width="stretch")
    if reg_pomo or reg_man:
        mins, tipo = (25, "Pomodoro") if reg_pomo else (minutos, "Manual")
        alt = []
        if ident and topicos.at[ident, "Status"] == "Não Iniciado":
            alt.append((ident, "Status", "Em Andamento"))
        if salvar(alt, [[dt.date.today(), nome_mat, cod, mins, tipo]]):
            avisar(f"{mins} min registrados em {nome_mat} ✓", "⏱️")
            st.rerun()


# ───────────────────────── Dados ─────────────────────────
erro_sync = baixar_do_github()
if erro_sync:
    st.warning(f"⚠️ Suas edições não estão sendo salvas online. {erro_sync}")
if not ARQ.exists():
    st.error(f"Não encontrei a planilha **{ARQ.name}** na pasta {BASE}. Coloque o app.py na mesma pasta dela.")
    st.stop()

topicos, registros, questoes, plano_feito, config = carregar(ARQ.stat().st_mtime)
ciclo = carregar_ciclo(ARQ_FASES.stat().st_mtime if ARQ_FASES.exists() else 0)
banca = carregar_banca(ARQ_BANCA.stat().st_mtime if ARQ_BANCA.exists() else 0)
base_estudos = carregar_base(tuple(f.stat().st_mtime for f in sorted(PASTA_ESTUDOS.glob("*.md"))))
agora = dt.datetime.now(ZoneInfo("America/Recife"))
hoje = agora.date()

# ───────────────────────── Concurso ativo: PMPE, PCPE ou Polícia Penal ─────────────────────────
OUTROS = json.loads(ARQ_CONCURSOS.read_text(encoding="utf-8")) if ARQ_CONCURSOS.exists() else {}
ROTULO_CONCURSO = {"PMPE": "🪖 PMPE", **{k: f"{c['icone']} {c['rotulo']}" for k, c in OUTROS.items()}}
PROVAS_DATAS = {"PMPE": PROVA, **{k: dt.date.fromisoformat(c["prova"]) for k, c in OUTROS.items()}}
if "concurso_ativo" not in st.session_state:
    _c = st.query_params.get("c", "PMPE")
    st.session_state.concurso_ativo = _c if _c in ROTULO_CONCURSO else "PMPE"
ATIVO = st.session_state.concurso_ativo
topicos_pmpe = topicos
INICIO_OUTROS = dt.date(2026, 12, 29)


def provas_escolhidas():
    """Provas que você vai fazer (guardadas em anotacoes.json, chave "_provas"). Definem o plano sem repetir assunto."""
    return ler_anotacoes().get("_provas", list(ROTULO_CONCURSO))


def topicos_do_concurso(chave):
    """Tópicos do edital. O que já existe na planilha da PMPE usa a mesma linha, então o progresso é um só."""
    conc, prog = OUTROS[chave], ler_progresso()
    por_cod = {r["Cód"]: (i, r) for i, r in topicos_pmpe.iterrows()}
    linhas = {}
    for d in conc["disciplinas"]:
        nome, cor, emoji = info_materia(d["aba"])
        for t in d["topicos"]:
            if t["cod"] in por_cod:
                ident, base = por_cod[t["cod"]]
                reg = base.to_dict()
            else:
                ident, p = f"EXTRA|{t['cod']}", prog.get(t["cod"], {})
                reg = {"linha": 0, "Cód": t["cod"], "Cargos": "", "Tópico": t["nome"], "Data Planejada": None,
                       "Data Estudada": para_data(p.get("Data Estudada")), "Nº Questões": int(p.get("Nº Questões") or 0),
                       "% Acerto": float(p.get("% Acerto") or 0), "Status": p.get("Status", "Não Iniciado"),
                       "Observações": p.get("Observações") or "", **{c: p.get(c, "Pendente") for c, _ in REVISOES}}
            reg.update({"aba": d["aba"], "Matéria": f"{emoji} {nome}", "MatériaNome": nome, "Cor": cor, "Fase": None})
            reg.update({c: c in d["cargos"] for c in conc["cargos"]})
            linhas[ident] = reg
    df = pd.DataFrame.from_dict(linhas, orient="index")
    df.index.name = "id"
    return df


def alternar_materias(chave, cods):
    """Fila que alterna as matérias, para não estudar a mesma vários dias seguidos."""
    filas = [[(d["aba"], t["cod"], t["nome"]) for t in d["topicos"] if t["cod"] in cods] for d in OUTROS[chave]["disciplinas"]]
    fila = []
    while any(filas):
        for f in filas:
            if f:
                fila.append(f.pop(0))
    return fila


def ciclo_do_concurso(chave):
    """Plano sugerido: só o que as provas anteriores da sua lista não cobrem; depois, revisão geral."""
    escolhidas = [k for k in ROTULO_CONCURSO if k in provas_escolhidas()]
    prova = PROVAS_DATAS[chave]
    todos = {t["cod"] for d in OUTROS[chave]["disciplinas"] for t in d["topicos"]}
    ja = set(topicos_pmpe["Cód"]) if "PMPE" in escolhidas else set()
    civil_junto = chave == "PPPE" and "PCPE" in escolhidas
    if civil_junto:
        ja |= {t["cod"] for d in OUTROS["PCPE"]["disciplinas"] for t in d["topicos"]}
    fila = alternar_materias(chave, todos - ja)
    dias = [INICIO_OUTROS + dt.timedelta(days=n) for n in range((prova - INICIO_OUTROS).days)]
    dias = [d for d in dias if d != dt.date(2027, 1, 1)]
    if civil_junto:  # domingos até a prova da PCPE; depois, todos os dias
        p_civil = PROVAS_DATAS["PCPE"]
        novos = [d for d in dias if d < p_civil - dt.timedelta(days=14) and d.weekday() == 6 for _ in range(2)]
        novos += [d for d in dias if p_civil < d < prova - dt.timedelta(days=2) for _ in range(2)]
        inicio_rev = prova - dt.timedelta(days=2)
    elif chave == "PCPE" and "PMPE" in escolhidas:  # a PMPE é duas semanas antes: dá para usar também a semana seguinte a ela
        inicio_rev = prova - dt.timedelta(days=7)
        novos = [d for d in dias if d < inicio_rev and d.weekday() != 6]
    else:
        inicio_rev = prova - dt.timedelta(days=14)
        novos = [d for d in dias if d < inicio_rev and d.weekday() != 6]
    if "PMPE" in escolhidas:  # semana final da PMPE fica livre
        novos = [d for d in novos if not PROVAS_DATAS["PMPE"] - dt.timedelta(days=7) <= d <= PROVAS_DATAS["PMPE"]]
    plano = {}
    for i, (aba, cod, nome) in enumerate(fila):
        d = novos[i * len(novos) // len(fila)]
        plano.setdefault(d, []).append({"Data": d, "Matéria": aba, "Tipo": "Tópico novo", "Revisar antes": "", "Cód": cod,
                                        "Tópico novo": nome, "Meta de Questões": 10})
    discs = OUTROS[chave]["disciplinas"]
    for n, d in enumerate(x for x in dias if x >= inicio_rev):
        for m in (discs[2 * n % len(discs)], discs[(2 * n + 1) % len(discs)]):
            plano.setdefault(d, []).append({"Data": d, "Matéria": m["aba"], "Tipo": "Revisão geral", "Cód": "", "Tópico novo": "",
                                            "Revisar antes": ", ".join(t["cod"] for t in m["topicos"][:8]), "Meta de Questões": 15})
    for linhas in plano.values():
        for n, r in enumerate(linhas, 1):
            r["Ordem"] = n
    return dict(sorted(plano.items()))


if ATIVO != "PMPE":
    _conc = OUTROS[ATIVO]
    CARGOS = list(_conc["cargos"])
    PROVA = PROVAS_DATAS[ATIVO]
    CONCURSOS = {k: {**c, "cargos": [k], "prova": PROVA, "banca": _conc["banca"]} for k, c in _conc["cargos"].items()}
    ETAPAS = [(dt.date.fromisoformat(d), e) for d, e in _conc["etapas"]]
    QUESTOES_PROVA = {aba: tuple(v) for aba, v in _conc["pesos"].items()}
    BANCA = BANCA_NOME = _conc["banca"]
    PERFIL_BANCA, MINIMO, TXT_TAF = _conc["perfil"], _conc["minimo"], _conc["taf"]
    DATA_TAF, CICLO_INICIO = dt.date.fromisoformat(_conc["taf_data"]), INICIO_OUTROS
    topicos = topicos_do_concurso(ATIVO)
    ciclo = ciclo_do_concurso(ATIVO)
    banca = {c: {"palavras": b["palavras"], "AOCP": ""} for c, b in banca.items()}  # a análise por tópico é da AOCP
st.session_state.setdefault("pagina", "inicio")
if st.query_params.get("p"):  # links dos cartões (ex.: "Ver planejamento →")
    st.session_state.pagina = st.query_params["p"]
    del st.query_params["p"]
pagina = st.session_state.pagina

if "aviso" in st.session_state:
    _msg, _ic = st.session_state.pop("aviso")
    st.toast(_msg, icon=_ic)

# ───────────────────────── Menu lateral ─────────────────────────
n_rev = len(revisoes_pendentes(topicos, hoje))
q_hoje = int(questoes.loc[questoes["Data"] == hoje, "Questões"].sum()) if len(questoes) else 0
meta_q_hoje = sum(r["Meta de Questões"] for r in ciclo.get(hoje, [])) or config["meta_q"]
meta, inicio = config["meta"], config["inicio"]
MENU = [  # (rótulo, página, ícone, grupo)
    ("Início", "inicio", "home", None),
    ("Raio-X", "raiox", "radar", None),
    ("Semana", "semana", None, "Planejamento"),
    ("Calendário", "calendario", None, "Planejamento"),
    ("O ano", "ano", None, "Planejamento"),
    ("Minha rotina", "rotina", None, "Planejamento"),
    ("Editais e trilhas", "editais", None, "Estudos"),
    (f"Revisões · {n_rev}" if n_rev else "Revisões", "revisoes", None, "Estudos"),
    (f"Questões · {q_hoje}/{meta_q_hoje}", "questoes", None, "Estudos"),
    ("Provas e simulados", "simulados", None, "Estudos"),
    ("Caderno de erros", "erros", None, "Estudos"),
    ("Anki", "anki", None, "Estudos"),
    ("Curso Legatus", "legatus", None, "Estudos"),
    ("Materiais", "materiais", None, "Estudos"),
    ("Comparativo", "comparativo", None, "Estudos"),
    ("Resumo do dia", "resumo_dia", "menu_book", None),
    ("Plano de carreira", "carreira", None, "Carreira"),
    ("Metas", "metas", None, "Carreira"),
    ("Concursos", "concursos", "explore", None),
    ("Relatórios", "relatorios", "bar_chart", None),
]
GRUPOS = {"Planejamento": "calendar_month", "Estudos": "menu_book", "Carreira": "work"}
ORDEM_MENU = ["inicio", "raiox", "Planejamento", "Estudos", "resumo_dia", "Carreira", "concursos", "relatorios"]


def _busca():
    if st.session_state.get("busca", "").strip():
        ir("busca")


with st.sidebar:
    st.markdown(f"<div class='marca'>Guia de Estudos<small>{ROTULO_CONCURSO[ATIVO].split(' ', 1)[1]} 2027</small></div>",
                unsafe_allow_html=True)

    def _trocar_concurso():
        novo_ = st.session_state.get("sel_concurso")
        if novo_:
            st.session_state.concurso_ativo = novo_
            st.session_state.materia_sel = None

    if st.session_state.get("sel_concurso") != ATIVO:
        st.session_state.sel_concurso = ATIVO
    st.segmented_control("Prova", list(ROTULO_CONCURSO), key="sel_concurso", format_func=ROTULO_CONCURSO.get,
                         on_change=_trocar_concurso, help="A dashboard inteira muda para a prova escolhida. "
                         "O progresso dos assuntos em comum vale para todas.")
    st.text_input("Buscar", placeholder="Buscar tópico ou lei", key="busca", label_visibility="collapsed",
                  icon=":material/search:", on_change=_busca)
    ativo_ = "editais" if pagina.startswith("conc:") else pagina
    for chave_menu in ORDEM_MENU:
        if chave_menu in GRUPOS:
            itens_ = [m for m in MENU if m[3] == chave_menu]
            with st.expander(chave_menu, expanded=True, icon=f":material/{GRUPOS[chave_menu]}:"):
                for rot, pg, _, _ in itens_:
                    st.button(rot, key=f"menu_{pg}", on_click=ir, args=(pg,), width="stretch",
                              type="primary" if ativo_ == pg else "secondary")
        else:
            rot, pg, ic, _ = next(m for m in MENU if m[1] == chave_menu)
            st.button(rot, key=f"menu_{pg}", on_click=ir, args=(pg,), width="stretch", icon=f":material/{ic}:",
                      type="primary" if ativo_ == pg else "secondary")
    st.caption(f"💾 Último salvamento: {st.session_state.get('ultimo_salvo', '—')}")
    if st.button("Recarregar planilha", icon=":material/refresh:", width="stretch",
                 help="Use depois de editar a planilha direto no Excel."):
        st.cache_data.clear()
        st.session_state.versao = st.session_state.get("versao", 0) + 1
        st.rerun()


def plano_do_dia(dia):
    """Checklist do ciclo: para cada matéria, revisar o que já viu, estudar o tópico novo e fazer as questões."""
    linhas = ciclo.get(dia, [])
    if not linhas:
        if dia < CICLO_INICIO:
            st.info(f"O ciclo começa em {CICLO_INICIO:%d/%m/%Y}. Até lá, revise o que já estudou e faça questões.")
        elif dia >= PROVA:
            st.info(TXT_TAF)
        else:
            st.info(TXT_FOLGA)
        return
    v = st.session_state.get("versao", 0)
    total = feitos = 0
    for r in linhas:
        aba = r["Matéria"]
        nome, cor, emoji = info_materia(aba)
        st.markdown(f"<div class='mat-dia' style='border-left-color:{cor}'><b>{r['Ordem']}º · {emoji} {nome}</b>"
                    f"<span>{r['Tipo']}</span></div>", unsafe_allow_html=True)
        itens = []
        if r["Revisar antes"]:
            itens.append((f"🔁 Revisar antes: {r['Revisar antes']}", None))
        if r["Cód"]:
            itens.append((f"📖 Estudar: {r['Cód']} · {r['Tópico novo']}", r["Cód"]))
        itens.append((f"❓ {r['Meta de Questões']} questões {BANCA} de {nome}{ETIQUETA}", None))
        for i, (txt, cod) in enumerate(itens):
            chave = f"plano_{dia}_{aba}_{i}_v{v}"
            marcado = plano_feito.get((dia, txt), False)
            total += 1
            feitos += marcado
            c1, c2 = st.columns([6, 1]) if cod else (st.container(), None)
            c1.checkbox(txt, value=marcado, key=chave,
                        on_change=lambda it=txt, ch=chave: salvar(plano=(dia, it, st.session_state[ch])))
            if cod and c2 is not None:
                ids = topicos.index[topicos["Cód"] == cod]
                if len(ids):
                    c2.button("Abrir", key=f"abrir_{chave}", on_click=ir, args=("estudar",),
                              kwargs={"estudo_id": ids[0]})
    st.caption(f"{feitos} de {total} itens feitos · comece pela 1ª matéria (a mais difícil do dia).")


# ═════════════ Página: cargo (Soldado ou Oficial) ═════════════
def pagina_concurso(chave, titulo=True):
    conc = CONCURSOS[chave]
    df = topicos[topicos[chave]]
    mat = st.session_state.get("materia_sel")
    if titulo:
        st.markdown(f'<div class="titulo">{conc["icone"]} <span>{conc["nome"]}</span></div>', unsafe_allow_html=True)
    st.markdown(f"<span class='chip'>Banca <b>{conc['banca']}</b></span>"
                f"<span class='chip'>Prova <b>{conc['prova']:%d/%m/%Y}</b> · faltam {(conc['prova'] - hoje).days} dias</span>"
                f"<span class='chip'>Turno <b>{conc['turno']}</b></span>"
                "<span class='chip'>Tópicos em comum atualizam em todas as provas</span>", unsafe_allow_html=True)
    st.caption(f"📋 Prova: {conc['matriz']}. {MINIMO}")
    st.write("")
    f_ = df["Status"].isin(FEITO).sum()
    p_ = f_ / len(df) * 100
    a1, a2, a3 = st.columns(3)
    with a1:
        kpi("Recorte concluído", fmt_p(p_), f"{f_} de {len(df)} tópicos", p_, "✅", "#22C55E")
    with a2:
        kpi("Taxa de acertos", fmt_p(taxa_acerto(df)), f"{int(df['Nº Questões'].sum())} questões", taxa_acerto(df), "🎯", "#3B82F6")
    with a3:
        kpi("Revisões para hoje", f"{len(revisoes_pendentes(df, hoje))}", "deste cargo", None, "🔁", "#F59E0B")
    st.write("")

    if mat:
        vis = df[df["Matéria"] == mat]
        st.markdown(f"### {mat}")
    else:
        vis = df
        res_c = resumo_materias(df)
        fig = px.bar(res_c, x="Matéria", y="% Concluído", color="Matéria", color_discrete_map=cores(res_c),
                     text="% Concluído", range_y=[0, 110])
        fig.update_traces(texttemplate="%{text:.0f}%", textposition="outside")
        fig.update_xaxes(title=None, tickangle=-20)
        st.plotly_chart(estilo(fig, 260, "Progresso por matéria"), width="stretch", key=f"graf_{chave}")

    filtro = st.pills("Status", STATUS, selection_mode="multi", default=STATUS, key=f"st_{chave}_{mat}")
    vis = vis[vis["Status"].isin(filtro or STATUS)]
    st.caption("✏️ Clique numa célula para editar. Cada alteração é salva sozinha na planilha original.")
    if len(vis):
        tabela_editavel(vis, f"tab_{chave}_{mat}")
        c1, c2 = st.columns([3, 1])
        abrir = c1.selectbox("Estudar um tópico desta lista", list(vis.index),
                             format_func=lambda i: f"{vis.at[i, 'Cód']} · {vis.at[i, 'Tópico']}",
                             key=f"abrir_{chave}_{mat}", label_visibility="collapsed")
        c2.button("📚 Estudar este tópico", width="stretch", on_click=ir, args=("estudar",),
                  kwargs={"estudo_id": abrir}, key=f"btn_abrir_{chave}_{mat}")
    else:
        st.caption("Nenhum tópico com esses filtros.")


# ═════════════ Materiais do curso (videoaulas e PDFs) ═════════════
def ler_json(arq):
    return json.loads(arq.read_text(encoding="utf-8")) if arq.exists() else {}


def legatus_progresso():
    """Aulas vistas e assuntos escolhidos por você (guardados em anotacoes.json, chave "_legatus")."""
    p = ler_anotacoes().get("_legatus", {})
    return set(p.get("vistas", [])), p.get("topicos", {})


def salvar_legatus(vistas, escolhidos):
    PASTA_ESTUDOS.mkdir(exist_ok=True)
    todas = ler_anotacoes()
    todas["_legatus"] = {"vistas": sorted(vistas), "topicos": escolhidos}
    ARQ_ANOTACOES.write_text(json.dumps(todas, ensure_ascii=False, indent=2), encoding="utf-8")
    enviar_ao_github(ARQ_ANOTACOES)


def legatus_rotulo(aula):
    nome = f"Aula {aula['titulo']}" if aula["titulo"][0].isdigit() else aula["titulo"]
    return nome + (f" · {aula['assunto']}" if aula["assunto"] else "") + (f" · {aula['min']} min" if aula["min"] else "")


def legatus_do_topico(cod):
    """Aulas do Legatus deste tópico. As que ainda não têm assunto definido aparecem à parte."""
    curso = ler_json(ARQ_LEGATUS)
    aba = next((t["aba"] for _, t in topicos.iterrows() if t["Cód"] == cod), None)
    vistas, escolhidos = legatus_progresso()
    certas, soltas = [], []
    for m in curso.get("modulos", []):
        for a in m["aulas"]:
            cods = [escolhidos[a["id"]]] if a["id"] in escolhidos else a["cods"]
            if cod in cods:
                certas.append(a)
            elif not cods and aba in m["abas"]:
                soltas.append(a)
    if not certas and not soltas:
        return
    st.markdown("#### 🎓 Curso Legatus")
    for a in certas:
        st.link_button(("✅ " if a["id"] in vistas else "▶ ") + legatus_rotulo(a), a["url"], width="stretch")
    if soltas:
        with st.expander(f"Outras aulas desta matéria, sem assunto definido ({len(soltas)})", expanded=not certas):
            st.caption("O curso não informa o assunto destas aulas. Ao assistir, escolha o tópico na página Curso Legatus.")
            for a in soltas:
                st.link_button(("✅ " if a["id"] in vistas else "▶ ") + legatus_rotulo(a), a["url"], width="stretch")


def materiais(cod, topico=""):
    nota = ler_anotacoes().get(cod, {})
    links = nota.get("links", [])

    legatus_do_topico(cod)
    st.markdown("#### 🎬 Videoaulas")
    videos = ler_json(ARQ_VIDEOS).get(cod, [])
    for v in videos:
        canal = v.get("canal", "")
        rotulo = v["titulo"] + (f" · {canal}" if canal and canal != "Não identificado" else "")
        if "watch?v=" in v["url"] or "youtu.be/" in v["url"]:
            with st.expander(f"▶ {rotulo}"):
                st.video(v["url"])
        else:  # playlist: abre no YouTube
            st.link_button(f"📃 Playlist: {rotulo}", v["url"], width="stretch")
    busca = "https://www.youtube.com/results?search_query=" + quote_plus(f"{topico or cod} aula concurso")
    st.link_button("🔎 Buscar mais aulas no YouTube", busca, width="stretch")
    for n, link in enumerate(links, 1):
        st.link_button(f"🔗 Meu link {n} · {link[:60]}", link, width="stretch")
    with st.form(f"link_{cod}", clear_on_submit=True):
        novo = st.text_input("Colar link de outra aula (Gran Cursos, YouTube...)", placeholder="https://...")
        if st.form_submit_button("➕ Adicionar link") and novo.strip():
            salvar_anotacao(cod, links=links + [novo.strip()])
            st.rerun()

    st.markdown("#### 📄 PDFs")
    # PDFs do curso (pasta PC-PE), já ligados a cada tópico em base_estudos/materiais_mapa.json
    opcoes = {}
    for rel in ler_json(ARQ_MAPA).get(cod, []):
        caminho = PASTA_CURSO / rel
        if caminho.exists():
            opcoes[caminho.stem] = caminho
    # PDFs do curso Legatus (pasta materiais/LEGATUS)
    for p in ler_json(ARQ_LEGATUS).get("pdfs", []):
        if cod in p["cods"] and (PASTA_MATERIAIS / p["arquivo"]).exists():
            pag = p["paginas"].get(cod)
            opcoes["Legatus · " + Path(p["arquivo"]).stem + (f" (págs. {pag})" if pag else "")] = PASTA_MATERIAIS / p["arquivo"]
    # PDFs avulsos na pasta materiais: entram os que têm o código no nome ou que foram vinculados
    PASTA_MATERIAIS.mkdir(exist_ok=True)
    avulsos = sorted(p.relative_to(PASTA_MATERIAIS).as_posix() for p in PASTA_MATERIAIS.rglob("*.pdf"))
    marcador = cod.replace("/", "-").lower()
    for rel in avulsos:
        if marcador in rel.lower() or rel in nota.get("pdfs", []):
            opcoes[Path(rel).stem] = PASTA_MATERIAIS / rel
    if not opcoes:
        if ler_json(ARQ_MAPA).get(cod) and not PASTA_CURSO.exists():
            st.caption(f"Os PDFs deste tópico estão na pasta {PASTA_CURSO} do seu computador. "
                       "Eles aparecem quando você abre o dashboard no PC.")
        else:
            st.caption("Nenhum PDF para este tópico ainda. Coloque o arquivo na pasta **materiais** "
                       f"com o código {cod} no nome, ou vincule abaixo.")
    else:
        nome = st.selectbox(f"PDF ({len(opcoes)} disponíveis)", list(opcoes), key=f"pdf_sel_{cod}")
        caminho = opcoes[nome]
        dados = caminho.read_bytes()
        try:
            st.pdf(dados, height=700)
        except Exception:
            st.caption("Para ver o PDF aqui dentro, rode uma vez: pip install streamlit-pdf")
        st.download_button(f"⬇️ Baixar {caminho.name}", dados, file_name=caminho.name, mime="application/pdf",
                           key=f"pdf_dl_{cod}")
    usados = set(opcoes.values())
    outros = [p for p in avulsos if PASTA_MATERIAIS / p not in usados]
    if outros:
        with st.expander("Vincular outro PDF da pasta materiais a este tópico"):
            extra = st.selectbox("Arquivo", outros, key=f"pdf_add_{cod}")
            if st.button("🔗 Vincular", key=f"pdf_btn_{cod}"):
                salvar_anotacao(cod, pdfs=nota.get("pdfs", []) + [extra])
                st.rerun()


# ═════════════ Mapa mental ═════════════
def mostrar_html(codigo, altura):
    if hasattr(st, "iframe"):
        st.iframe(codigo, height=altura)
    else:
        components.html(codigo, height=altura, scrolling=True)


def _marcado(txt):
    """Texto do resumo -> HTML seguro, mantendo negrito e itálico."""
    t = html.escape(txt.strip(), quote=False)
    t = re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", t)
    return re.sub(r"(?<!\*)\*([^*]+)\*(?!\*)", r"<i>\1</i>", t)


def ramos_do_texto(texto):
    """Cada linha vira um ramo: (ideia central, [detalhes])."""
    ramos = []
    for linha in texto.splitlines():
        t = re.sub(r"^\s*(?:[-*•]\s+|\d+[.)]\s+|#+\s*)", "", linha).strip()
        if not t or re.fullmatch(r"\*\*[^*]+\*\*", t):
            continue
        m = re.match(r"(.{3,90}?):\s+(.+)", t)
        if m and m.group(1).count("**") % 2 == 0:
            ideia, resto = m.group(1), m.group(2)
        else:
            m = re.match(r"(\*\*[^*]+\*\*(?:\s*\([^)]*\))?)[\s,]+(.{12,})", t)
            ideia, resto = (m.group(1), m.group(2)) if m else (t, "")
        partes = re.split(r"(?<=[a-zà-ú0-9)*\"])\.\s+(?=[A-ZÀ-Ú*\"])|;\s+", resto) if resto else []
        ramos.append((ideia, [p.rstrip(".") for p in partes if p.strip()]))
    return ramos


def mapa_mental(titulo, texto):
    ramos = ramos_do_texto(texto)
    if not ramos:
        st.info("Ainda não há texto para montar o mapa mental.")
        return
    paleta = ["#2563EB", "#0F766E", "#B45309", "#7C3AED", "#BE123C", "#15803D", "#0369A1", "#A21CAF"]
    itens = "".join(
        f"<li style='--c:{paleta[i % len(paleta)]}'><details open><summary>{_marcado(ideia)}</summary>"
        + ("<ul>" + "".join(f"<li>{_marcado(d)}</li>" for d in dets) + "</ul>" if dets else "")
        + "</details></li>" for i, (ideia, dets) in enumerate(ramos))
    pagina_html = f"""<style>
body{{margin:0;font:14px/1.4 Inter,Segoe UI,sans-serif;color:#1e293b;background:#fff}}
.b{{padding:10px 12px;display:flex;gap:8px}} button{{border:1px solid #94a3b8;background:#fff;border-radius:8px;padding:6px 12px;cursor:pointer;font:inherit}}
.m{{display:flex;align-items:flex-start;padding:4px 14px 18px}} .r{{position:sticky;top:8px;flex:0 0 165px;box-sizing:border-box;background:#1e3a5f;color:#fff;border-radius:16px;padding:14px;text-align:center;font-weight:600}}
.g{{list-style:none;margin:0;padding:0 0 0 26px;flex:1;position:relative}} .g>li{{position:relative;padding:5px 0 5px 22px}}
.g>li::before{{content:"";position:absolute;left:0;top:0;bottom:0;border-left:2px solid #94a3b8}}
.g>li:first-child::before{{top:25px}} .g>li:last-child::before{{bottom:50%}} .g>li:only-child::before{{display:none}}
.g>li::after{{content:"";position:absolute;left:0;top:50%;width:22px;border-top:2px solid var(--c)}}
.g::before{{content:"";position:absolute;left:0;top:25px;width:26px;border-top:2px solid #94a3b8}}
details{{border-left:5px solid var(--c);background:color-mix(in srgb,var(--c) 7%,#fff);border-radius:10px;padding:7px 12px}}
summary{{cursor:pointer;color:var(--c);font-weight:600}} details ul{{margin:5px 0 2px;padding-left:20px}} details li::marker{{color:var(--c)}}
@media(max-width:600px){{.m{{display:block;padding:4px 8px 14px}}.r{{position:static;margin-bottom:8px}}.g{{padding-left:0}}.g::before{{display:none}}}}
@media print{{.b{{display:none}} details,.r{{print-color-adjust:exact;-webkit-print-color-adjust:exact;break-inside:avoid}}}}
</style><div class="b"><button onclick="abre(true)">Abrir tudo</button><button onclick="abre(false)">Só as ideias</button>
<button onclick="print()">Imprimir ou salvar em PDF</button></div>
<div class="m"><div class="r">{_marcado(titulo)}</div><ul class="g">{itens}</ul></div>
<script>function abre(v){{document.querySelectorAll('details').forEach(d=>d.open=v)}}</script>"""
    linhas = sum(1 + len(i) // 75 + sum(1 + len(d) // 75 for d in ds) for i, ds in ramos)
    mostrar_html(pagina_html, min(1100, 110 + 30 * len(ramos) + 21 * linhas))
    st.caption("Clique em uma ideia para esconder os detalhes e tente lembrar antes de abrir.")


# ═════════════ Podcast (dois apresentadores) ═════════════
@st.cache_data(show_spinner=False)
def carregar_podcasts(_mtime):
    """Lê podcasts/roteiros.txt: '## CÓD' e falas em linhas 'Ana: ...' ou 'Léo: ...'."""
    eps = {}
    for bloco in re.split(r"^## ", ARQ_PODCAST.read_text(encoding="utf-8"), flags=re.M)[1:]:
        cod, _, corpo = bloco.partition("\n")
        eps[cod.strip()] = re.findall(r"^(Ana|Léo):\s*(.+?)\s*$", corpo, flags=re.M)
    return eps


def texto_falado(t):
    """Deixa o texto do resumo bom de ouvir."""
    t = re.sub(r"[*_`]", "", t)
    for de, para in ((r"\barts\.\s*", "artigos "), (r"\bart\.\s*", "artigo "), (r"§§\s*", "parágrafos "), (r"§\s*", "parágrafo "),
                     (r"\bnº\s*", "número "), (r"\bCF\b", "Constituição"), (r"\s*→\s*", ", leva a, "), (r"\s*=\s*", " é igual a ")):
        t = re.sub(de, para, t)
    return t.strip()


def roteiro_automatico(topico, conteudo):
    """Conversa montada com o resumo e os flashcards, para tópicos sem roteiro escrito."""
    pontos = [texto_falado(p) for p in pontos_do_resumo(conteudo["resumo"])]
    if not pontos:
        return []
    pontes = ["E o que mais eu preciso saber?", "Certo. Qual é o próximo ponto?", "Entendi. Continua.",
              "Anotado. E depois?", "Isso ajuda muito. O que vem agora?"]
    falas = [("Ana", f"Oi! O tema de hoje é: {texto_falado(topico)}. Por onde a gente começa?")]
    for i, p in enumerate(pontos):
        falas.append(("Léo", p))
        if i < len(pontos) - 1:
            falas.append(("Ana", pontes[i % len(pontes)]))
    if conteudo["flashcards"]:
        falas.append(("Ana", "Agora me testa! Quem está ouvindo pode responder junto."))
        for p, r in conteudo["flashcards"]:
            falas += [("Léo", texto_falado(p)), ("Ana", texto_falado(r))]
    falas.append(("Léo", "Muito bem. Agora resolva algumas questões deste assunto para fixar."))
    return falas


def podcast(cod, topico, conteudo):
    eps = carregar_podcasts(ARQ_PODCAST.stat().st_mtime) if ARQ_PODCAST.exists() else {}
    falas, escrito = eps.get(cod), True
    if not falas:
        falas, escrito = roteiro_automatico(topico, conteudo), False
    if not falas:
        st.info("Ainda não há resumo para montar o podcast deste tópico.")
        return
    minutos = max(1, round(sum(len(t.split()) for _, t in falas) / 145))
    st.caption(f"🎙️ Ana e Léo conversam sobre o tema · cerca de {minutos} min"
               + ("" if escrito else " · conversa montada automaticamente com o resumo e os flashcards, sem exemplos extras"))
    dados = json.dumps([{"q": q, "t": t} for q, t in falas], ensure_ascii=False).replace("</", "<\\/")
    mostrar_html(r"""<style>
body{margin:0;font:15px/1.5 Inter,Segoe UI,sans-serif;color:#1e293b;background:#fff}
.c{position:sticky;top:0;background:#fff;padding:12px;border-bottom:1px solid #cbd5e1;display:flex;flex-wrap:wrap;gap:8px;align-items:center;z-index:2}
button,select{border:1px solid #94a3b8;background:#fff;border-radius:8px;padding:7px 11px;font:inherit;font-size:14px;color:inherit}
button{cursor:pointer} #go{background:#1e3a5f;color:#fff;border-color:#1e3a5f;min-width:104px} label{font-size:13px;color:#475569} select{max-width:210px}
.f{margin:9px 12px;padding:9px 13px;border-radius:14px;max-width:78%;cursor:pointer;border:2px solid transparent}
.Ana{background:#fce7f3}.Léo{background:#dbeafe;margin-left:auto}.f b{display:block;font-size:12.5px}.on{border-color:#1e3a5f}
#av{padding:0 12px;font-size:13px;color:#9a3412}</style>
<div class="c"><button id="go">▶ Ouvir</button><button id="an" aria-label="Fala anterior">◀</button><button id="px" aria-label="Próxima fala">▶▶</button>
<label>Velocidade <select id="ve"><option value=".85">0,85x</option><option value="1" selected>1x</option><option value="1.2">1,2x</option><option value="1.5">1,5x</option></select></label>
<label>Ana <select id="va"></select></label><label>Léo <select id="vl"></select></label></div><p id="av"></p><div id="l"></div>
<script>
const F=__FALAS__,S=window.speechSynthesis,$=i=>document.getElementById(i);let i=0,toca=false,vez=0,V=[];
const L=$('l');F.forEach((f,n)=>{const d=document.createElement('div');d.className='f '+f.q;const b=document.createElement('b');b.textContent=f.q;
 d.append(b,f.t);d.onclick=()=>{i=n;toca=true;fala()};L.append(d)});
const guarda=(k,v)=>{try{localStorage.setItem(k,v)}catch(e){}},le=k=>{try{return localStorage.getItem(k)}catch(e){return null}};
function vozes(){V=S?S.getVoices().filter(v=>/^pt[-_]BR/i.test(v.lang)):[];if(S&&!V.length)V=S.getVoices().filter(v=>/^pt/i.test(v.lang));
 const ele=/antonio|daniel|male|donato|fabio|humberto|julio|nicolau|valerio|felipe/i,ela=/francisca|maria|thalita|luciana|google|brenda|elza|giovanna|leila|leticia|manuela|yara/i;
 const nat=x=>/natural|online/i.test(x.name)?0:1,ord=[...V].sort((a,b)=>nat(a)-nat(b));
 const a=ord.find(v=>ela.test(v.name)&&!/antonio|daniel/i.test(v.name))||ord[0],l=ord.find(v=>ele.test(v.name)&&!/female/i.test(v.name))||ord.find(v=>v!==a)||a;
 for(const [s,p,k] of [['va',a,'pod_ana'],['vl',l,'pod_leo']]){const e=$(s);e.innerHTML='';V.forEach(v=>{const o=document.createElement('option');o.value=v.voiceURI;
  o.textContent=v.name.replace(/Microsoft |\(.*?\)| - .*/g,'').trim()||v.name;e.append(o)});const g=le(k);e.value=V.some(v=>v.voiceURI===g)?g:(p?p.voiceURI:'');e.onchange=()=>{guarda(k,e.value);if(toca)fala()}}
 $('av').textContent=!S?'Este navegador não lê textos em voz alta. Use o Chrome ou o Edge.':!V.length?'Nenhuma voz em português encontrada. Abra no Microsoft Edge ou instale uma voz em português no Windows.':
  V.length<2?'Só há uma voz em português aqui, então o tom muda entre os dois. No Microsoft Edge há vozes mais naturais.':'';}
function marca(){[...L.children].forEach((d,n)=>d.classList.toggle('on',n===i));const d=L.children[i];if(d&&toca)scrollTo({top:d.offsetTop-130,behavior:'smooth'});$('go').textContent=toca?'❚❚ Pausar':'▶ Ouvir'}
function fala(){if(!S)return;const eu=++vez;S.cancel();marca();if(!toca)return;const f=F[i],uri=$(f.q==='Ana'?'va':'vl').value,v=V.find(x=>x.voiceURI===uri);
 const um=$('va').value===$('vl').value;const ps=f.t.match(/[^.!?;:]+[.!?;:]*/g)||[f.t];let k=0;
 const prox=()=>{if(eu!==vez||!toca)return;if(k>=ps.length){if(i<F.length-1){i++;setTimeout(()=>{if(eu===vez)fala()},260)}else{toca=false;i=0;marca()}return}
  const u=new SpeechSynthesisUtterance(ps[k++]);u.lang='pt-BR';if(v)u.voice=v;u.rate=+$('ve').value;u.pitch=um?(f.q==='Ana'?1.2:.75):1;
  u.onend=prox;u.onerror=e=>{if(eu===vez&&!/cancel|interrupt/.test(e.error)){toca=false;marca();$('av').textContent='Não consegui tocar esta voz. Escolha outra na lista.'}};S.speak(u)};
 setTimeout(prox,60)}
$('go').onclick=()=>{toca=!toca;fala()};$('an').onclick=()=>{i=Math.max(0,i-1);fala()};$('px').onclick=()=>{i=Math.min(F.length-1,i+1);fala()};$('ve').onchange=()=>{if(toca)fala()};
vozes();if(S)S.onvoiceschanged=vozes;addEventListener('pagehide',()=>S&&S.cancel());marca();
</script>""".replace("__FALAS__", dados), 560)
    st.download_button("⬇️ Baixar o roteiro (.txt)", "\n\n".join(f"{q}: {t}" for q, t in falas),
                       file_name=f"podcast_{cod}.txt", key=f"pod_dl_{cod}")


# ═════════════ Página: estudar ═════════════
def pagina_estudar():
    st.markdown('<div class="titulo">📚 <span>Estudar</span></div>', unsafe_allow_html=True)
    ids = list(topicos.index)
    atual = st.session_state.get("estudo_id")
    if atual not in ids:
        atual = ids[0]
    c1, c2 = st.columns([1, 2])
    mats = list(dict.fromkeys(topicos["Matéria"]))
    mat = c1.selectbox("Matéria", mats, index=mats.index(topicos.at[atual, "Matéria"]), key=f"est_mat_{atual}")
    sub = topicos[topicos["Matéria"] == mat]
    if atual not in sub.index:
        atual = sub.index[0]
    escolhido = c2.selectbox("Tópico", list(sub.index), index=list(sub.index).index(atual),
                             format_func=lambda i: f"{sub.at[i, 'Cód']} · {sub.at[i, 'Tópico']}", key=f"est_top_{mat}_{atual}")
    if escolhido != st.session_state.get("estudo_id"):
        st.session_state.estudo_id = escolhido
        st.rerun()
    t = topicos.loc[escolhido]
    cod = t["Cód"]
    concursos = " e ".join(k for k in CONCURSOS if t[k])
    st.markdown(f"<span class='chip' style='border-color:{t['Cor']}'>{t['Matéria']}</span>"
                f"<span class='chip'>Cód <b>{cod}</b></span><span class='chip'>Cai em <b>{concursos}</b></span>"
                f"<span class='chip'>Status <b>{t['Status']}</b></span>"
                + (f"<span class='chip'>Peso <b>{t['Fase']}</b></span>" if not vazio(t["Fase"]) else ""),
                unsafe_allow_html=True)
    st.markdown(f"## {t['Tópico']}")

    conteudo = base_estudos.get(cod, {"resumo": "", "flashcards": []})
    analise = banca.get(cod, {"palavras": [], "AOCP": ""})
    aba_res, aba_pod, aba_pts, aba_banca, aba_mat, aba_fc, aba_nota, aba_prog = st.tabs(
        ["📖 Resumo", "🎧 Podcast", "📌 Pontos para anotar", "🎯 Como a banca cobra", "🎬 Materiais", "🃏 Flashcards",
         "✍️ Minhas anotações", "✅ Progresso"])
    with aba_mat:
        materiais(cod, t["Tópico"])
    with aba_res:
        if analise["palavras"]:
            st.markdown("🔑 " + "".join(f"<span class='chip'>{p}</span>" for p in analise["palavras"]),
                        unsafe_allow_html=True)
            st.write("")
        if conteudo["resumo"]:
            if st.toggle("🧠 Ver como mapa mental", key=f"mapa_res_{cod}"):
                mapa_mental(t["Tópico"], conteudo["resumo"])
            else:
                st.markdown(conteudo["resumo"])
            st.caption("Resumo de apoio. Confira sempre na lei seca e no edital.")
        else:
            st.info(f"Ainda não há resumo para {cod}. Escreva o seu em **Minhas anotações** ou acrescente em "
                    f"base_estudos/{t['aba']}.md.")
    with aba_pod:
        podcast(cod, t["Tópico"], conteudo)
    with aba_pts:
        pontos = pontos_do_resumo(conteudo["resumo"])
        if pontos:
            st.caption("Os pontos que mais caem neste tópico. Copie para as suas anotações e complete com as suas palavras.")
            for n, ponto in enumerate(pontos, 1):
                st.markdown(f"**{n}.** {ponto}")
            if st.button("➕ Copiar pontos para Minhas anotações", key=f"copiar_{cod}"):
                nota_atual = ler_anotacoes().get(cod, {})
                texto_novo = (nota_atual.get("texto", "").rstrip() + "\n\n" if nota_atual.get("texto") else "") + \
                    "\n".join(f"- {p}" for p in pontos)
                salvar_anotacao(cod, texto=texto_novo)
                st.toast("Pontos copiados para Minhas anotações ✓", icon="📌")
        else:
            st.info("Ainda não há pontos para este tópico.")
    with aba_banca:
        st.markdown(f"#### {BANCA_NOME} · cai em {concursos}")
        st.markdown(f"<div class='resumo'><b>Neste assunto:</b> {analise['AOCP'] or 'estude pelo resumo e resolva questões recentes da banca.'}"
                    f"<br><br><small style='color:{APAGADO}'>Estilo da banca: {PERFIL_BANCA}</small></div>",
                    unsafe_allow_html=True)
        st.write("")
        links_questoes(t, f"est_{cod}")
        st.caption("Tendências observadas em provas anteriores, e não garantia de cobrança. Resolva questões recentes da banca.")
    with aba_fc:
        cartas = conteudo["flashcards"]
        if not cartas:
            st.info("Ainda não há flashcards para este tópico.")
        else:
            k = f"fc_{cod}"
            st.session_state.setdefault(k, 0)
            i = st.session_state[k] % len(cartas)
            mostrar = st.session_state.get(f"{k}_ver", False)
            pergunta, resposta = cartas[i]
            st.markdown(f"<div class='flash'><small>Cartão {i + 1} de {len(cartas)}</small>{pergunta}</div>",
                        unsafe_allow_html=True)
            if mostrar:
                st.markdown(f"<div class='flash' style='margin-top:10px;border-color:{VINHO_CLARO}'>"
                            f"<small>Resposta</small>{resposta}</div>", unsafe_allow_html=True)
            st.write("")
            b1, b2, b3 = st.columns(3)
            b1.button("👁️ Mostrar resposta", width="stretch", key=f"{k}_b1",
                      on_click=lambda: st.session_state.update({f"{k}_ver": True}))
            b2.button("◀ Anterior", width="stretch", key=f"{k}_b2",
                      on_click=lambda: st.session_state.update({k: i - 1, f"{k}_ver": False}))
            b3.button("Próximo ▶", width="stretch", key=f"{k}_b3",
                      on_click=lambda: st.session_state.update({k: i + 1, f"{k}_ver": False}))
    with aba_nota:
        nota = ler_anotacoes().get(cod, {})
        if st.toggle("🧠 Ver minhas anotações como mapa mental", key=f"mapa_nota_{cod}"):
            st.caption("Cada linha vira um ramo. Escreva assim: Ideia: detalhe um; detalhe dois")
            mapa_mental(t["Tópico"], nota.get("texto", ""))
        with st.form(f"nota_{cod}"):
            texto = st.text_area("Suas anotações (aceita **negrito**, listas com - etc.)", nota.get("texto", ""),
                                 height=260)
            links = st.text_area("Links de aulas, PDFs e leis (um por linha)", "\n".join(nota.get("links", [])), height=90)
            if st.form_submit_button("💾 Salvar anotações"):
                salvar_anotacao(cod, texto=texto, links=[l.strip() for l in links.splitlines() if l.strip()])
                st.toast("Anotações salvas ✓", icon="✍️")
        if nota.get("links"):
            st.markdown("**Links salvos:**  \n" + "  \n".join(f"- {l}" for l in nota["links"]))
    with aba_prog:
        n1, n2 = st.columns(2)
        novo_status = n1.selectbox("Status do tópico", STATUS, index=STATUS.index(t["Status"]), key=f"status_{cod}")
        if novo_status != t["Status"]:
            alt = [(escolhido, "Status", novo_status)]
            if novo_status in FEITO and not t["Data Estudada"]:
                alt.append((escolhido, "Data Estudada", hoje))
            if salvar(alt):
                avisar(f"{cod} marcado como {novo_status} ✓", "✅")
                st.rerun()
        n2.metric("Questões · % acerto", f"{t['Nº Questões']} · {t['% Acerto']:.0f}%")
        registrar_estudo(topicos, f"est_{cod}", cod_fixo=cod)

    pos = ids.index(escolhido)
    st.write("")
    p1, _, p2 = st.columns([1, 2, 1])
    if pos > 0:
        p1.button("◀ Tópico anterior", width="stretch", on_click=ir, args=("estudar",), kwargs={"estudo_id": ids[pos - 1]})
    if pos < len(ids) - 1:
        p2.button("Próximo tópico ▶", width="stretch", on_click=ir, args=("estudar",), kwargs={"estudo_id": ids[pos + 1]})


# ═════════════ Questões (meta por dia e por matéria) ═════════════
# Matérias de cada dia da semana na grade (segunda = 0). Igual ao cronograma - MATÉRIAS.xlsx.
GRADE_MATERIAS = {
    0: ["Língua_Portuguesa", "Direito_Constitucional", "História_de_Pernambuco"],
    1: ["Raciocínio_e_Estatística", "Direito_Penal_e_Processual", "Direitos_Humanos"],
    2: ["Informática", "Direito_Penal_e_Processual", "Direito_Militar"],
    3: ["Língua_Portuguesa", "Legislação_Extravagante", "Direito_Administrativo"],
    4: ["Direito_Constitucional", "Legislação_Extravagante", "Língua_Estrangeira"],
    5: ["Raciocínio_e_Estatística", "Direito_Administrativo"],
    6: [],
}
FONTES = ["QConcursos", "TecConcursos", "Simulado", "Outro"]


def disciplina_site(t):
    cod = t["Cód"]
    if cod.startswith("EST-"):
        return "Estatística"
    if cod.startswith("PROC-PENAL"):
        return "Direito Processual Penal"
    if cod in ("DIR-MIL-02", "DIR-MIL-05", "DIR-MIL-06", "DIR-MIL-07"):
        return "Direito Processual Penal Militar"
    if cod.startswith("ESP-"):
        return "Espanhol"
    if cod.startswith("RED-"):
        return "Redação"
    return DISCIPLINA_SITE.get(t["aba"], t["MatériaNome"])


def assunto_curto(topico):
    txt = re.split(r"[:(;]", str(topico))[0].strip()
    return " ".join(txt.split()[:8])


def links_questoes(t, chave):
    """Botões que abrem a busca de questões da AOCP sobre o tópico no QConcursos e no TecConcursos."""
    disc, assunto = disciplina_site(t), assunto_curto(t["Tópico"])
    st.markdown("#### ❓ Questões deste assunto")
    c1, c2 = st.columns(2)
    for col, nome, site in ((c1, "QConcursos", "qconcursos.com"), (c2, "TecConcursos", "tecconcursos.com.br")):
        busca = "https://www.google.com/search?q=" + quote_plus(f'site:{site} "{BANCA_NOME}" {disc} {assunto}')
        col.link_button(f"🔎 {nome} · {BANCA}", busca, width="stretch")
    st.caption("No site, use o filtro de questões e copie estes campos:")
    st.code(f"Banca: {BANCA_NOME}\nDisciplina: {disc}\nAssunto: {assunto}", language=None)


def materias_do_dia(dia):
    """Matérias do ciclo no dia (na ordem: a mais difícil primeiro); sem ciclo, usa a grade padrão."""
    if dia in ciclo:
        return [r["Matéria"] for r in ciclo[dia]]
    planejadas = list(dict.fromkeys(topicos.loc[topicos["Data Planejada"] == dia, "aba"]))
    return planejadas or GRADE_MATERIAS[dia.weekday()]


def registrar_questoes(chave, aba_padrao=None):
    abas = list(dict.fromkeys(topicos["aba"]))
    with st.form(f"form_q_{chave}", clear_on_submit=True):
        c1, c2 = st.columns([1, 2])
        aba = c1.selectbox("Matéria", abas, index=abas.index(aba_padrao) if aba_padrao in abas else 0,
                           format_func=lambda a: " ".join(info_materia(a)[::-2]))
        sub = topicos[topicos["aba"] == aba]
        opcoes = [""] + list(sub.index)
        ident = c2.selectbox("Tópico (opcional)", opcoes,
                             format_func=lambda i: "— vários tópicos / não sei —" if not i
                             else f"{topicos.at[i, 'Cód']} · {str(topicos.at[i, 'Tópico'])[:60]}")
        d1, d2, d3 = st.columns(3)
        feitas = d1.number_input("Questões feitas", 0, 500, 10, 1)
        acertos = d2.number_input("Acertos", 0, 500, 0, 1)
        fonte = d3.selectbox("Onde fez", FONTES)
        if st.form_submit_button("💾 Registrar questões", width="stretch"):
            if feitas <= 0:
                st.warning("Coloque quantas questões você fez.")
                return
            if acertos > feitas:
                st.warning("Os acertos não podem passar do total de questões.")
                return
            nome = info_materia(aba)[0]
            cod = topicos.at[ident, "Cód"] if ident else ""
            alt = []
            if ident:
                q0, p0 = topicos.at[ident, "Nº Questões"], topicos.at[ident, "% Acerto"]
                total = q0 + feitas
                alt += [(ident, "Nº Questões", total), (ident, "% Acerto", round((q0 * p0 + acertos * 100) / total, 1))]
                if topicos.at[ident, "Status"] == "Não Iniciado":
                    alt.append((ident, "Status", "Em Andamento"))
            if salvar(alt, novas_questoes=[[hoje, nome, cod, int(feitas), int(acertos), fonte]]):
                avisar(f"{feitas} questões de {nome} registradas ✓ ({acertos / feitas:.0%} de acerto)", "❓")
                st.rerun()


def pagina_questoes():
    st.markdown('<div class="titulo">❓ <span>Questões</span></div>', unsafe_allow_html=True)
    st.caption(f"Resolva no QConcursos ou no TecConcursos, filtrando pela banca **{BANCA_NOME}**, e registre aqui "
               "quantas fez e acertou. O app soma por dia e por matéria.")
    meta_dia = sum(r["Meta de Questões"] for r in ciclo.get(hoje, [])) or int(config["meta_q"])
    q = questoes.copy()
    q_hoje = q[q["Data"] == hoje] if len(q) else q
    seg = hoje - dt.timedelta(days=hoje.weekday())
    q_sem = q[q["Data"] >= seg] if len(q) else q
    feitas_hoje, acertos_hoje = (q_hoje["Questões"].sum(), q_hoje["Acertos"].sum()) if len(q_hoje) else (0, 0)
    feitas_sem = q_sem["Questões"].sum() if len(q_sem) else 0
    meta_sem = sum(r["Meta de Questões"] for d in pd.date_range(seg, seg + dt.timedelta(days=6)).date
                   for r in ciclo.get(d, [])) or int(config["meta_q"]) * 6
    total, total_ac = (q["Questões"].sum(), q["Acertos"].sum()) if len(q) else (0, 0)
    k1, k2, k3 = st.columns(3)
    with k1:
        kpi("Hoje", f"{int(feitas_hoje)} / {meta_dia}", f"{acertos_hoje / feitas_hoje:.0%} de acerto" if feitas_hoje else "nenhuma ainda",
            feitas_hoje / meta_dia * 100, "❓", "#F59E0B")
    with k2:
        kpi("Nesta semana", f"{int(feitas_sem)} / {meta_sem}", "segunda a domingo", feitas_sem / meta_sem * 100, "📅", "#22D3EE")
    with k3:
        tq = int(topicos["Nº Questões"].sum())  # inclui as questões que vieram da planilha antiga
        kpi("Acerto geral", fmt_p(taxa_acerto(topicos)), f"{tq} questões no total", taxa_acerto(topicos), "🎯", "#3B82F6")
    st.write("")

    st.markdown("### 🎯 Meta de hoje por matéria")
    mats = materias_do_dia(hoje)
    if not mats:
        st.info(f"Hoje não há matéria no ciclo: faça {meta_dia} questões das matérias em que você mais errou na semana.")
        mats = []
    metas_ciclo = {r["Matéria"]: r["Meta de Questões"] for r in ciclo.get(hoje, [])}
    por_mat_padrao = meta_dia // len(mats) if mats else 0
    for aba in mats:
        nome, cor, emoji = info_materia(aba)
        por_mat = metas_ciclo.get(aba, por_mat_padrao)
        feitas = q_hoje.loc[q_hoje["Matéria"] == nome, "Questões"].sum() if len(q_hoje) else 0
        acert = q_hoje.loc[q_hoje["Matéria"] == nome, "Acertos"].sum() if len(q_hoje) else 0
        ok = "✅" if feitas >= por_mat else "▫️"
        titulo = f"{ok} {emoji} {nome} · {int(feitas)} de {por_mat} questões" + (f" · {acert / feitas:.0%} de acerto" if feitas else "")
        with st.expander(titulo, expanded=feitas < por_mat):
            sub = topicos[topicos["aba"] == aba]
            hoje_top = sub[sub["Data Planejada"] == hoje]
            recentes = sub[sub["Data Estudada"].map(lambda d: bool(d) and (hoje - d).days <= 7)]
            sugest = pd.concat([hoje_top, recentes])
            sugest = sugest[~sugest.index.duplicated()]
            if sugest.empty:
                sugest = sub[sub["Status"] != "Não Iniciado"].head(3)
            if sugest.empty:
                sugest = sub.head(1)
            escolhido = st.selectbox("Assunto para as questões", list(sugest.index), key=f"q_sel_{aba}",
                                     format_func=lambda i: f"{topicos.at[i, 'Cód']} · {topicos.at[i, 'Tópico']}")
            links_questoes(topicos.loc[escolhido], f"q_{aba}")
            registrar_questoes(f"hoje_{aba}", aba)

    with st.expander("➕ Registrar questões de outra matéria"):
        registrar_questoes("outra")

    st.markdown("### 📅 Semana por matéria")
    pesos = {a: sum(v) for a, v in QUESTOES_PROVA.items()}
    soma = sum(pesos.values())
    linhas = []
    for aba, p in pesos.items():
        nome = info_materia(aba)[0]
        f = q_sem.loc[q_sem["Matéria"] == nome, "Questões"].sum() if len(q_sem) else 0
        a = q_sem.loc[q_sem["Matéria"] == nome, "Acertos"].sum() if len(q_sem) else 0
        meta_m = max(5, round(meta_sem * p / soma / 5) * 5)
        na_prova = " · ".join(f"{c[:4]}. {q}" if len(CARGOS) > 1 else str(q) for c, q in zip(CARGOS, QUESTOES_PROVA[aba]))
        linhas.append({"Matéria": f"{info_materia(aba)[2]} {nome}", "Na prova": na_prova if ATIVO == "PMPE" else f"≈ {na_prova}",
                       "Meta da semana": meta_m, "Feitas": int(f), "Progresso": min(100.0, f / meta_m * 100),
                       "% Acerto": round(a / f * 100, 1) if f else None})
    st.dataframe(pd.DataFrame(linhas), hide_index=True, width="stretch", column_config={
        "Progresso": st.column_config.ProgressColumn("Progresso", min_value=0, max_value=100, format="%.0f%%"),
        "% Acerto": st.column_config.NumberColumn("% Acerto", format="%.0f%%")})
    st.caption("A meta da semana é dividida pelo peso de cada matéria na prova (com ≈, é estimativa: o edital só fixa o total do bloco). Acerto abaixo de 70%? "
               "Volte ao resumo do assunto antes de fazer mais questões.")

    if len(q):
        st.markdown("### 📈 Histórico")
        dias14 = pd.date_range(hoje - dt.timedelta(days=13), hoje).date
        por_dia = q.groupby("Data")[["Questões", "Acertos"]].sum()
        serie = pd.DataFrame({"Dia": dias14,
                              "Questões": [por_dia["Questões"].get(d, 0) for d in dias14],
                              "Acertos": [por_dia["Acertos"].get(d, 0) for d in dias14]})
        fig = go.Figure()
        fig.add_bar(x=serie["Dia"], y=serie["Questões"], name="Feitas", marker_color="#3a1820")
        fig.add_bar(x=serie["Dia"], y=serie["Acertos"], name="Acertos", marker_color=VINHO_CLARO)
        fig.add_hline(y=meta_dia, line_dash="dot", line_color=APAGADO, annotation_text=f"meta {meta_dia}",
                      annotation_font_color=APAGADO)
        fig.update_layout(barmode="overlay")
        fig.update_xaxes(tickformat="%d/%m")
        st.plotly_chart(estilo(fig, titulo="Questões por dia · últimos 14 dias"), width="stretch")
        with st.expander("Ver registros"):
            st.dataframe(q.sort_values("Data", ascending=False), hide_index=True, width="stretch",
                         column_config={"Data": st.column_config.DateColumn(format="DD/MM/YYYY")})


# ═════════════ Página: revisões ═════════════
def pagina_revisoes():
    st.markdown('<div class="titulo">🔁 <span>Revisões</span></div>', unsafe_allow_html=True)
    st.caption("As revisões de 24h, 7, 15 e 30 dias contam a partir de **Estudado em**. "
               "Marque ✔ quando fizer; fica gravado como 'Feito' na planilha.")
    pend = revisoes_pendentes(topicos, hoje)
    if pend.empty:
        st.success("Nenhuma revisão vencida. 👏")
    else:
        pend = pend.sort_values("Vence em").reset_index(drop=True)
        pend.insert(0, "Feito", False)
        ed = st.data_editor(
            pend, hide_index=True, width="stretch", key=f"rev_v{st.session_state.get('versao', 0)}",
            column_order=["Feito", "Matéria", "Cód", "Tópico", "Revisão", "Vence em", "Atraso (dias)"],
            disabled=["Matéria", "Cód", "Tópico", "Revisão", "Vence em", "Atraso (dias)"],
            column_config={"Feito": st.column_config.CheckboxColumn("✔", width="small"),
                           "Vence em": st.column_config.DateColumn("Vence em", format="DD/MM/YYYY"),
                           "Tópico": st.column_config.TextColumn(width="large")})
        marcadas = ed[ed["Feito"]]
        if len(marcadas):
            alt = [(r["id"], r["Coluna"], "Feito") for _, r in marcadas.iterrows()]
            for ident in marcadas["id"].unique():
                feitas_agora = set(marcadas.loc[marcadas["id"] == ident, "Coluna"])
                faltam = [c for c, _ in REVISOES if topicos.at[ident, c] == "Pendente" and c not in feitas_agora]
                if not faltam and topicos.at[ident, "Status"] == "Concluído":
                    alt.append((ident, "Status", "Revisado"))
            if salvar(alt):
                avisar("Revisão registrada ✓", "🔁")
                st.rerun()
    prox = revisoes_pendentes(topicos, hoje + dt.timedelta(days=7))
    prox = prox[prox["Vence em"] > hoje] if not prox.empty else prox
    if not prox.empty:
        with st.expander(f"Próximos 7 dias · {len(prox)} revisões"):
            st.dataframe(prox.sort_values("Vence em")[["Vence em", "Matéria", "Cód", "Tópico", "Revisão"]],
                         hide_index=True, width="stretch",
                         column_config={"Vence em": st.column_config.DateColumn(format="DD/MM/YYYY")})


# ═════════════ Página: resumo do dia ═════════════
def topicos_do_dia():
    """Tópicos planejados para hoje, estudados hoje ou com estudo registrado hoje."""
    ids = set(topicos.index[(topicos["Data Planejada"] == hoje) | (topicos["Data Estudada"] == hoje)])
    if len(registros):
        cods = set(registros.loc[registros["Data"] == hoje, "Cód"].dropna().astype(str))
        ids |= set(topicos.index[topicos["Cód"].isin(cods)])
    return [i for i in topicos.index if i in ids]


def pagina_resumo_dia():
    st.markdown('<div class="titulo">📝 Resumo <span>do dia</span></div>', unsafe_allow_html=True)
    st.caption(f"{hoje:%d/%m/%Y} · Junta resumo, pontos para anotar, palavras-chave e como a banca cobra, separados por matéria.")
    sugeridos = topicos_do_dia()
    escolha = st.multiselect(
        "Assuntos de hoje", list(topicos.index), default=sugeridos, key=f"resumo_dia_{hoje}",
        format_func=lambda i: f"{topicos.at[i, 'Matéria'].split(' ', 1)[0]} {topicos.at[i, 'Cód']} · {topicos.at[i, 'Tópico'][:60]}",
        placeholder="Escolha os assuntos que você estudou ou vai estudar hoje")
    if not sugeridos:
        st.caption("Dica: os assuntos entram aqui sozinhos quando têm data planejada ou estudada hoje, "
                   "ou quando você registra um pomodoro neles.")
    if not escolha:
        return
    texto_md = [f"# Resumo do dia · {hoje:%d/%m/%Y}\n"]
    sel = topicos.loc[escolha]
    for mat, grupo in sel.groupby("Matéria", sort=False):
        st.markdown(f"## {mat}")
        texto_md.append(f"\n## {mat}\n")
        for ident, t in grupo.iterrows():
            cod = t["Cód"]
            conteudo = base_estudos.get(cod, {"resumo": ""})
            analise = banca.get(cod, {"palavras": [], "AOCP": ""})
            with st.expander(f"{cod} · {t['Tópico']}", expanded=True):
                if analise["palavras"]:
                    st.markdown("🔑 " + "".join(f"<span class='chip'>{p}</span>" for p in analise["palavras"]),
                                unsafe_allow_html=True)
                pontos = pontos_do_resumo(conteudo["resumo"])
                if pontos:
                    st.markdown("**📌 Pontos para anotar**\n" + "\n".join(f"- {p}" for p in pontos))
                if analise["AOCP"]:
                    st.markdown(f"**🎯 AOCP:** {analise['AOCP']}")
                st.button("📚 Abrir para estudar", key=f"rd_abrir_{ident}", on_click=ir, args=("estudar",),
                          kwargs={"estudo_id": ident})
            texto_md.append(f"\n### {cod} · {t['Tópico']}\n")
            if analise["palavras"]:
                texto_md.append("Palavras-chave: " + "; ".join(analise["palavras"]) + "\n")
            texto_md += [f"- {p}" for p in pontos]
            if analise["AOCP"]:
                texto_md.append(f"\nComo a AOCP cobra: {analise['AOCP']}")
    st.download_button("⬇️ Baixar resumo do dia", "\n".join(texto_md), file_name=f"resumo_{hoje:%Y-%m-%d}.md",
                       mime="text/markdown")


# ═════════════ Apoio do visual "Guia de Estudos" ═════════════
DIAS_PT = ["segunda-feira", "terça-feira", "quarta-feira", "quinta-feira", "sexta-feira", "sábado", "domingo"]
DIAS_CURTO = ["SEG", "TER", "QUA", "QUI", "SEX", "SÁB", "DOM"]
MESES = ["janeiro", "fevereiro", "março", "abril", "maio", "junho", "julho", "agosto", "setembro", "outubro",
         "novembro", "dezembro"]
REV_ROTULO = {"R1 (24h)": "D+1", "R2 (7d)": "D+7", "R3 (15d)": "D+15", "R4 (30d)": "D+30"}
TOPICO_POR_COD = dict(zip(topicos["Cód"], topicos["Tópico"]))
FIM_NOVOS = max([d for d, rs in ciclo.items() if any(r["Cód"] for r in rs)], default=PROVA)
ABA_SIMULADOS, ABA_ERROS, ABA_ANKI = "Simulados", "Caderno_Erros", "Anki"
CAB_EXTRA = {
    ABA_SIMULADOS: ["Data", "Prova", "Acertos", "Questões", "Redação (nota)", "Observações"],
    ABA_ERROS: ["Data", "Matéria", "Cód", "O que errei", "Por que errei", "O certo é", "Revisado"],
    ABA_ANKI: ["Data", "Cód", "Pergunta", "Resultado"],
}


def encurtar(txt, n):
    return txt if len(txt) <= n else txt[:n].rsplit(" ", 1)[0] + "…"


def data_longa(d):
    return f"{DIAS_PT[d.weekday()]}, {d.day} de {MESES[d.month - 1]} de {d.year}"


def saudacao():
    h = agora.hour
    return "Bom dia" if 5 <= h < 12 else "Boa tarde" if h < 18 else "Boa noite"


def fase_semana(d):
    if d < CICLO_INICIO:
        return "Fase 0 · aquecimento"
    sem = (d - CICLO_INICIO).days // 7 + 1
    if d <= FIM_NOVOS:
        return f"Fase 1 · tópicos novos · semana {sem}"
    if d < PROVA:
        return f"Fase 2 · reta final · semana {sem}"
    return "Depois da prova · TAF e próximas etapas"


def fmt_min(m):
    h, m = divmod(int(round(m)), 60)
    return f"{h} h {m:02d}" if h else f"{m} min"


def ler_extra(aba):
    cab = CAB_EXTRA[aba]
    try:
        wb = load_workbook(ARQ, data_only=True, read_only=True)
        if aba not in wb.sheetnames:
            return pd.DataFrame(columns=cab)
        linhas = [list(r[:len(cab)]) + [None] * (len(cab) - len(r[:len(cab)]))
                  for r in wb[aba].iter_rows(min_row=2, values_only=True) if r and not vazio(r[0])]
    except Exception:
        return pd.DataFrame(columns=cab)
    df = pd.DataFrame(linhas, columns=cab)
    df["Data"] = df["Data"].map(para_data)
    df["linha"] = range(2, len(df) + 2)
    return df


def salvar_extra(aba, nova=None, editar=None):
    """Grava numa aba extra da planilha (simulados, caderno de erros, anki). editar = (linha, coluna, valor)."""
    try:
        fazer_backup()
        wb = load_workbook(ARQ)
        if aba not in wb.sheetnames:
            wb.create_sheet(aba).append(CAB_EXTRA[aba])
        ws = wb[aba]
        if nova:
            ws.append(nova)
            ws.cell(ws.max_row, 1).number_format = "DD/MM/YYYY"
        if editar:
            ws.cell(editar[0], CAB_EXTRA[aba].index(editar[1]) + 1).value = editar[2]
        wb.save(ARQ)
        enviar_ao_github(ARQ)
    except PermissionError:
        st.error("⚠️ Não consegui salvar: a planilha está aberta no Excel. Feche o arquivo e tente de novo.")
        return False
    st.cache_data.clear()
    st.session_state.versao = st.session_state.get("versao", 0) + 1
    st.session_state.ultimo_salvo = dt.datetime.now().strftime("%H:%M:%S")
    return True


FOLGA = "folga" if ATIVO == "PMPE" else "outra prova"
TXT_FOLGA = ("Dia de folga no ciclo. Descanse! 😊" if ATIVO == "PMPE" else
             "Hoje não há assunto exclusivo desta prova. Siga o plano das outras provas da sua lista ou faça as revisões.")
ETIQUETA = "" if ATIVO == "PMPE" else f" ({OUTROS[ATIVO]['rotulo']})"  # não mistura as marcações de provas diferentes


def itens_do_dia(dia):
    """Atividades do ciclo no dia, na ordem: revisar a matéria, estudar o tópico novo, fazer as questões."""
    itens = []
    linhas = ciclo.get(dia, [])
    apertado = plano_feito.get((dia, ITEM_APERTADO), False)
    for n, r in enumerate(linhas):
        nome, cor, emoji = info_materia(r["Matéria"])
        so_questoes = apertado and n > 0
        if r["Revisar antes"] and not so_questoes:
            cods = [c.strip() for c in str(r["Revisar antes"]).split(",") if c.strip()]
            itens.append({"titulo": f"Revisar {nome}", "sub": encurtar(", ".join(assunto_curto(TOPICO_POR_COD.get(c, c)) for c in cods), 150),
                          "tag": "revisão", "txt": f"🔁 Revisar antes: {r['Revisar antes']}", "min": min(40, 6 * len(cods)),
                          "cor": cor})
        if r["Cód"] and not so_questoes:
            itens.append({"titulo": f"{nome} · {r['Cód']}", "sub": r["Tópico novo"], "tag": "novo",
                          "txt": f"📖 Estudar: {r['Cód']} · {r['Tópico novo']}", "min": 50, "cod": r["Cód"], "cor": cor})
        itens.append({"titulo": f"Questões de {nome}", "sub": f"{r['Meta de Questões']} questões {BANCA} no QConcursos ou TecConcursos",
                      "tag": "questões", "txt": f"❓ {r['Meta de Questões']} questões {BANCA} de {nome}{ETIQUETA}",
                      "min": int(r["Meta de Questões"] or 10) * 2.5, "questoes": True, "cor": cor})
    return itens


ITEM_APERTADO = "⚡ Dia apertado"


def marcos():
    lista = [(CICLO_INICIO, "Começa o ciclo 1", True), (FIM_NOVOS, "Fim dos tópicos novos", True),
             (FIM_NOVOS + dt.timedelta(days=1), "Reta final: só revisão e questões", True)]
    lista += [(d, "Simulado completo", True) for d in SIMULADOS_SUGERIDOS]
    lista += [(d, e, False) for d, e in ETAPAS]
    return sorted(lista)


SIMULADOS_SUGERIDOS = [dt.date(2027, 1, 9), dt.date(2027, 1, 23), dt.date(2027, 2, 6), dt.date(2027, 2, 13)]
if ATIVO != "PMPE":
    SIMULADOS_SUGERIDOS = [dt.date.fromisoformat(d) for d in OUTROS[ATIVO]["simulados"]]


def cabecalho(sobre, titulo, sub=""):
    st.markdown(f"<div class='sobre'>{sobre}</div><div class='titulo'>{titulo}</div>"
                + (f"<div class='sub'>{sub}</div>" if sub else ""), unsafe_allow_html=True)
    st.write("")


# ═════════════ Página: Início ═════════════
def pagina_inicio():
    esq, dir_ = st.columns([2, 1.05], gap="large")
    with esq:
        st.markdown(f"<div class='sobre'>{data_longa(hoje)}</div><div class='titulo'>{saudacao()}, Chris.</div>"
                    f"<div class='sub'>{fase_semana(hoje)}</div><div class='linha'></div>", unsafe_allow_html=True)
        feitos = int(topicos["Status"].isin(FEITO).sum())
        andam = int((topicos["Status"] == "Em Andamento").sum())
        n = len(topicos) or 1
        pct = feitos / n * 100
        horas = registros["Minutos"].sum() / 60 if len(registros) else 0.0
        ac = taxa_acerto(topicos)
        dominio = (topicos["Status"].isin(FEITO) & (topicos["% Acerto"] >= 80)).sum() / n * 100
        st.markdown(
            f"<div class='edital-rot'>Edital {ROTULO_CONCURSO[ATIVO]} ({' e '.join(CONCURSOS)})</div>"
            f"<div class='edital-lin'><span class='bigpct'>{pct:.0f}%</span><small>{feitos} de {len(topicos)} tópicos vistos"
            f" · {andam} em andamento</small></div>"
            f"<div class='barra2'><div style='width:{pct:.1f}%;background:#7FA9D6'></div>"
            f"<div style='width:{andam / n * 100:.1f}%;background:#C9DCF0'></div></div>"
            f"<div class='stats'><div><span class='ico'>◷</span><div><b>{fmt_h(horas).replace(',0 h', ' h')}</b>"
            f"<small>de estudo registrado</small></div></div>"
            f"<div><span class='ico'>◎</span><div><b>{fmt_p(ac) if ac else '—'}</b><small>de acertos em "
            f"{int(topicos['Nº Questões'].sum())} questões</small></div></div>"
            f"<div><span class='ico'>❒</span><div><b>{dominio:.0f}%</b><small>de domínio (80%+ de acerto)</small></div></div></div>",
            unsafe_allow_html=True)

        itens = itens_do_dia(hoje)
        pend = revisoes_pendentes(topicos, hoje)
        pend = pend.sort_values("Vence em") if len(pend) else pend
        total_min = sum(i["min"] for i in itens) + 10 * len(pend)
        feitos_hoje = sum(plano_feito.get((hoje, i["txt"]), False) for i in itens)
        v = st.session_state.get("versao", 0)
        with st.container(key="plano"):
            st.markdown(f"<div class='plano-cab'><span>Seu plano de hoje</span><small>{feitos_hoje} de "
                        f"{len(itens) + len(pend)} atividades · {fmt_min(total_min)}</small></div>", unsafe_allow_html=True)
            if plano_feito.get((hoje, ITEM_APERTADO), False):
                st.caption("⚡ Modo dia apertado: só a 1ª matéria completa e as questões das outras.")
            for k, (_, r) in enumerate(pend.head(3).iterrows() if len(pend) else []):
                c0, c1, c2 = st.columns([.06, .76, .18])
                c0.checkbox("feito", key=f"ini_rev_{r['id']}_{r['Coluna']}_v{v}", label_visibility="collapsed",
                            on_change=lambda i=r["id"], c=r["Coluna"]: salvar([(i, c, "Feito")]))
                c1.markdown(f"<div class='it'><b>Revisão {REV_ROTULO[r['Coluna']]}</b><small>{r['Tópico']}</small></div>",
                            unsafe_allow_html=True)
                c2.markdown("<div class='tag'>revisão</div>", unsafe_allow_html=True)
            if len(pend) > 3:
                st.button(f"mais {len(pend) - 3} revisões", type="tertiary", on_click=ir, args=("revisoes",), key="ini_mais_rev")
            if not itens:
                if hoje < CICLO_INICIO:
                    st.info(f"O ciclo começa em {CICLO_INICIO:%d/%m/%Y}. Hoje, revise o que já estudou e faça questões.")
                elif hoje >= PROVA:
                    st.info(TXT_TAF)
                else:
                    st.info(TXT_FOLGA)
            for k, it in enumerate(itens):
                c0, c1, c2 = st.columns([.06, .76, .18])
                chave = f"ini_{hoje}_{k}_v{v}"
                c0.checkbox("feito", value=plano_feito.get((hoje, it["txt"]), False), key=chave, label_visibility="collapsed",
                            on_change=lambda t=it["txt"], ch=chave: salvar(plano=(hoje, t, st.session_state[ch])))
                c1.markdown(f"<div class='it'><b>{it['titulo']}</b><small>{it['sub']}</small></div>", unsafe_allow_html=True)
                c2.markdown(f"<div class='tag'>{it['tag']} · {fmt_min(it['min'])}</div>", unsafe_allow_html=True)
                if it.get("cod"):
                    ids = topicos.index[topicos["Cód"] == it["cod"]]
                    if len(ids):
                        c2.button("começar", type="tertiary", key=f"ini_com_{k}", on_click=ir, args=("estudar",),
                                  kwargs={"estudo_id": ids[0]})
                elif it.get("questoes"):
                    c2.button("abrir", type="tertiary", key=f"ini_q_{k}", on_click=ir, args=("questoes",))
            st.write("")
            b1, b2, _ = st.columns([1.25, .85, 1.2])
            primeiro = next((topicos.index[topicos["Cód"] == i["cod"]][0] for i in itens
                             if i.get("cod") and (topicos["Cód"] == i["cod"]).any()), None)
            b1.button("Iniciar sessão de estudos", icon=":material/play_arrow:", type="primary", width="stretch",
                      on_click=ir, args=("estudar",), kwargs={"estudo_id": primeiro} if primeiro else {}, key="ini_sessao")
            b2.button("Ver semana", icon=":material/calendar_today:", width="stretch", on_click=ir, args=("semana",),
                      key="ini_semana")
            st.button("Dia apertado? Ajustar a rotina", type="tertiary", on_click=ir, args=("rotina",), key="ini_apertado")

    with dir_:
        seg = hoje - dt.timedelta(days=hoje.weekday())
        dias_html = ""
        for i in range(7):
            d = seg + dt.timedelta(days=i)
            its = itens_do_dia(d)
            feitos_d = sum(plano_feito.get((d, x["txt"]), False) for x in its)
            ponto = "●" if its and feitos_d == len(its) else "◐" if feitos_d else "○" if its else "–"
            dias_html += (f"<a href='?c={ATIVO}&p=semana' target='_self' class='{'hoje' if d == hoje else ''}'>"
                          f"<small>{DIAS_CURTO[i]}</small><b>{d.day}</b><i>{ponto}</i></a>")
        st.markdown(f"<div class='card'><div class='ch'>Semana "
                    f"{max(1, (hoje - CICLO_INICIO).days // 7 + 1)}<a href='?c={ATIVO}&p=semana' target='_self'>Ver planejamento →</a></div>"
                    f"<div class='semana'>{dias_html}</div></div>", unsafe_allow_html=True)

        prim = next((r for r in ciclo.get(hoje, []) if r["Cód"]), None)
        dica = (banca.get(prim["Cód"], {}).get("AOCP") if prim else "") or PERFIL_BANCA
        titulo_dica = f"Como a {BANCA} cobra" if BANCA == "AOCP" else f"Como o {BANCA} cobra"
        if prim and banca.get(prim["Cód"], {}).get("AOCP"):
            dica = f"<b>{prim['Cód']} · {assunto_curto(prim['Tópico novo'])}:</b> {dica}"
        st.markdown(f"<div class='card'><div class='ch'>{titulo_dica}<a href='?c={ATIVO}&p=estudar' target='_self'>Estudar →</a></div>"
                    f"<p>{dica}</p></div>", unsafe_allow_html=True)

        prox = [m for m in marcos() if m[0] >= hoje][:6]
        lin = "".join(f"<div class='marco'><span class='lab'>{t}{'<span class=badge>plano</span>' if plano else ''}</span>"
                      f"<b>{d.day} {MESES[d.month - 1][:3]}</b></div>" for d, t, plano in prox)
        st.markdown(f"<div class='card'><div class='ch'>Próximos marcos<a href='?c={ATIVO}&p=ano' target='_self'>Ver o ano →</a></div>{lin}</div>",
                    unsafe_allow_html=True)
        faltam = (PROVA - hoje).days
        if faltam >= 0:
            st.markdown(f"<div class='card'><div class='ch'>Contagem regressiva</div><p><b style='font-size:1.6rem;color:{ROSE}'>"
                        f"{faltam} dias</b> para a prova ({PROVA:%d/%m/%Y}) · "
                        + " · ".join(f"{c['icone']} {k}: {c['turno']}" for k, c in CONCURSOS.items()) + "</p></div>",
                        unsafe_allow_html=True)


# ═════════════ Página: Raio-X ═════════════
def pagina_raiox():
    cabecalho("Diagnóstico", "Raio-X", "Onde você está forte, onde está fraca e o que falta no recorte.")
    horas = registros["Minutos"].sum() / 60 if len(registros) else 0.0
    planejadas = meta / 7 * max(1, (hoje - inicio).days + 1)
    feitos = int(topicos["Status"].isin(FEITO).sum())
    pct = feitos / len(topicos) * 100 if len(topicos) else 0
    tot_q = int(topicos["Nº Questões"].sum())
    k1, k2, k3, k4 = st.columns(4)
    with k1:
        kpi("Horas estudadas", fmt_h(horas), f"de {fmt_h(planejadas)} planejadas", horas / planejadas * 100 if planejadas else 0,
            "⏱️", "#5B86B8")
    with k2:
        kpi("Recorte concluído", fmt_p(pct), f"{feitos} de {len(topicos)} tópicos", pct, "✅", "#3E9A6B")
    with k3:
        kpi("Questões feitas", f"{tot_q}", f"{q_hoje} hoje", None, "❓", "#C98A1B")
    with k4:
        ac = taxa_acerto(topicos)
        kpi("Taxa de acertos", fmt_p(ac), "meta: 70% ou mais", ac, "🎯", "#2F5C8A")
    st.write("")
    res = resumo_materias(topicos)
    g1, g2 = st.columns([1.6, 1], gap="medium")
    with g1:
        fig = go.Figure()
        fig.add_bar(y=res["Matéria"], x=res["% Concluído"], orientation="h", name="Concluído",
                    marker_color="#7FA9D6", text=[f"{v:.0f}%" for v in res["% Concluído"]], textposition="outside")
        fig.update_xaxes(range=[0, 110], title=None)
        fig.update_yaxes(autorange="reversed", title=None)
        st.plotly_chart(estilo(fig, 400, "Quanto do recorte você já viu, por matéria"), width="stretch", key="rx_conc")
    with g2:
        cont = topicos["Status"].replace({"Revisado": "Concluído"}).value_counts()
        rot = ["Concluído", "Em Andamento", "Não Iniciado"]
        fig = go.Figure(go.Pie(labels=rot, values=[int(cont.get(r, 0)) for r in rot], hole=.72, sort=False,
                               marker=dict(colors=["#2F5C8A", "#7FA9D6", "#E3ECF5"]), textinfo="none"))
        fig.add_annotation(text=f"<b>{pct:.0f}%</b><br><span style='font-size:12px'>concluído</span>",
                           showarrow=False, font=dict(size=26, color=ROSE))
        fig.update_layout(showlegend=True, legend=dict(orientation="h", y=-0.05))
        st.plotly_chart(estilo(fig, 400, "Status dos tópicos"), width="stretch", key="rx_donut")
    com_q = res[res["questoes"] > 0]
    if len(com_q):
        fig = px.bar(com_q, x="Matéria", y="% Acerto", text="% Acerto", color_discrete_sequence=["#2F5C8A"])
        fig.update_traces(texttemplate="%{text:.0f}%", textposition="outside")
        fig.add_hline(y=70, line_dash="dot", line_color="#C98A1B", annotation_text="meta 70%")
        fig.update_xaxes(title=None, tickangle=-20)
        fig.update_yaxes(range=[0, 110], title=None)
        st.plotly_chart(estilo(fig, 320, "Acerto nas questões, por matéria"), width="stretch", key="rx_acerto")
    c1, c2 = st.columns(2, gap="medium")
    with c1:
        st.markdown("<div class='card-tit'>Pontos fracos (acerto abaixo de 85%)</div>", unsafe_allow_html=True)
        fracos = topicos[(topicos["Nº Questões"] > 0) & (topicos["% Acerto"] < 85)].sort_values("% Acerto")
        if len(fracos):
            st.dataframe(fracos[["Matéria", "Cód", "Tópico", "Nº Questões", "% Acerto"]], hide_index=True, width="stretch",
                         column_config={"% Acerto": st.column_config.NumberColumn(format="%.0f%%")})
        else:
            st.caption("Nenhum tópico abaixo de 85% por enquanto. 👏")
    with c2:
        st.markdown("<div class='card-tit'>Ainda não vistos, por matéria</div>", unsafe_allow_html=True)
        nv = topicos[topicos["Status"] == "Não Iniciado"].groupby("Matéria").size().rename("Tópicos").reset_index()
        st.dataframe(nv.sort_values("Tópicos", ascending=False), hide_index=True, width="stretch")


# ═════════════ Planejamento ═════════════
def pagina_semana():
    desloc = st.session_state.get("sem_desloc", 0)
    seg = hoje - dt.timedelta(days=hoje.weekday()) + dt.timedelta(weeks=desloc)
    cabecalho("Planejamento", "Semana", f"{seg:%d/%m} a {seg + dt.timedelta(days=6):%d/%m/%Y} · {fase_semana(seg + dt.timedelta(days=3))}")
    a, b, c, _ = st.columns([1, 1, 1, 4])
    a.button("← Anterior", on_click=lambda: st.session_state.update(sem_desloc=desloc - 1), width="stretch")
    b.button("Esta semana", on_click=lambda: st.session_state.update(sem_desloc=0), width="stretch")
    c.button("Próxima →", on_click=lambda: st.session_state.update(sem_desloc=desloc + 1), width="stretch")
    cols = st.columns(7, gap="small")
    for i, col in enumerate(cols):
        d = seg + dt.timedelta(days=i)
        its = itens_do_dia(d)
        feitos_d = sum(plano_feito.get((d, x["txt"]), False) for x in its)
        corpo = ""
        for r in ciclo.get(d, []):
            nome, cor, emoji = info_materia(r["Matéria"])
            corpo += (f"<div class='m' style='border-color:{cor}'>{r['Ordem']}º {nome}"
                      f"<small>{r['Cód'] or 'revisão + questões'} · {r['Meta de Questões']} questões</small></div>")
        if not corpo:
            corpo = "<div class='m' style='border-color:#C98A1B'>PROVA</div>" if d == PROVA else f"<small>{FOLGA}</small>"
        col.markdown(f"<div class='dia {'hoje' if d == hoje else ''}'><small>{DIAS_CURTO[i]}</small> <span class='n'>{d.day}</span>"
                     f"<small style='float:right;color:#6B7C93'>{feitos_d}/{len(its)}</small>{corpo}</div>",
                     unsafe_allow_html=True)
    st.write("")
    dia_sel = st.selectbox("Ver o checklist de um dia", [seg + dt.timedelta(days=i) for i in range(7)],
                           index=hoje.weekday() if desloc == 0 else 0,
                           format_func=lambda d: f"{DIAS_PT[d.weekday()].capitalize()}, {d:%d/%m}")
    plano_do_dia(dia_sel)


def pagina_calendario():
    meses = [(2026, 12), (2027, 1), (2027, 2)] + ([(2027, 3)] if ATIVO != "PMPE" else [])
    padrao = next((i for i, (y, m) in enumerate(meses) if (y, m) == (hoje.year, hoje.month)), 0)
    cabecalho("Planejamento", "Calendário", "Cada dia mostra as matérias do ciclo, na ordem em que você estuda.")
    rot = [f"{MESES[mm - 1].capitalize()} {yy}" for yy, mm in meses]
    esc = st.segmented_control("Mês", rot, default=rot[padrao], key="cal_mes", label_visibility="collapsed") or rot[padrao]
    y, m = meses[rot.index(esc)]
    primeiro = dt.date(y, m, 1)
    ini = primeiro - dt.timedelta(days=primeiro.weekday())
    html = "".join(f"<div class='cab'>{d}</div>" for d in DIAS_CURTO)
    for k in range(42):
        d = ini + dt.timedelta(days=k)
        if k >= 35 and d.month != m:
            break
        cls = ["d"] + (["fora"] if d.month != m else []) + (["hoje"] if d == hoje else []) + (["prova"] if d == PROVA else [])
        linhas = "".join(f"<div>{info_materia(r['Matéria'])[2]} {info_materia(r['Matéria'])[0]}</div>" for r in ciclo.get(d, []))
        if d == PROVA:
            linhas = "<div>📝 PROVA</div>"
        elif not linhas and CICLO_INICIO <= d < PROVA:
            linhas = f"<div style='color:#6B7C93'>{FOLGA}</div>"
        html += f"<div class='{' '.join(cls)}'><b>{d.day}</b>{linhas}</div>"
    st.markdown(f"<div class='cal'>{html}</div>", unsafe_allow_html=True)


def pagina_ano():
    cabecalho("Planejamento", "O ano", "Do começo do ciclo até a posse: fases do estudo e etapas do concurso.")
    fases = pd.DataFrame([
        {"Etapa": "Fase 1 · tópicos novos", "Início": CICLO_INICIO, "Fim": FIM_NOVOS, "Tipo": "Seu plano"},
        {"Etapa": "Fase 2 · revisão + questões", "Início": FIM_NOVOS + dt.timedelta(days=1), "Fim": PROVA, "Tipo": "Seu plano"},
        {"Etapa": "Preparação para o TAF", "Início": PROVA + dt.timedelta(days=1), "Fim": DATA_TAF, "Tipo": "Seu plano"},
    ] + [{"Etapa": e, "Início": d, "Fim": d + dt.timedelta(days=3), "Tipo": "Concurso"} for d, e in ETAPAS])
    fig = px.timeline(fases, x_start="Início", x_end="Fim", y="Etapa", color="Tipo",
                      color_discrete_map={"Seu plano": "#7FA9D6", "Concurso": "#253A55"})
    fig.update_yaxes(autorange="reversed", title=None)
    fig.update_xaxes(tickformat="%m/%Y")
    fig.add_vline(x=dt.datetime.combine(hoje, dt.time()).timestamp() * 1000, line_dash="dot", line_color="#C98A1B")
    fig.update_layout(showlegend=True, legend=dict(orientation="h", y=1.1))
    st.plotly_chart(estilo(fig, 420), width="stretch", key="ano_tl")
    lin = "".join(f"<div class='marco'><span class='lab'>{t}{'<span class=badge>plano</span>' if p else ''}</span>"
                  f"<b>{d:%d/%m/%Y}</b></div>" for d, t, p in marcos())
    st.markdown(f"<div class='card'><div class='ch'>Todos os marcos</div>{lin}</div>", unsafe_allow_html=True)
    st.caption("Datas previstas no edital e nas retificações. Confira sempre no site da banca.")


def pagina_rotina():
    cabecalho("Planejamento", "Minha rotina", "As regras do seu ciclo e o ajuste para dias apertados.")
    ap = plano_feito.get((hoje, ITEM_APERTADO), False)
    st.markdown("<div class='card'><div class='ch'>Dia apertado?</div><p>Ligue abaixo e o plano de hoje fica só com a 1ª matéria "
                "(a mais difícil) completa e as questões das outras. Amanhã volta ao normal.</p></div>", unsafe_allow_html=True)
    novo = st.toggle("Hoje está apertado", value=ap, key=f"apertado_{hoje}_v{st.session_state.get('versao', 0)}")
    if novo != ap and salvar(plano=(hoje, ITEM_APERTADO, novo)):
        st.rerun()
    if ATIVO != "PMPE":
        st.markdown("<div class='card'><div class='ch'>Regras deste plano</div>"
                    "<p>1. Aqui entram só os assuntos que as provas anteriores da sua lista não cobrem. O que é comum você estuda uma vez.</p>"
                    "<p>2. As matérias se alternam. Termine cada tópico com 10 questões da banca.</p>"
                    f"<p>3. Tópicos novos até {FIM_NOVOS:%d/%m/%Y}. Depois, revisão geral e questões até a prova.</p>"
                    "<p>4. Vai fazer só algumas provas? Ajuste em <b>Concursos</b> e o plano se refaz.</p></div>", unsafe_allow_html=True)
    else:
        st.markdown("<div class='card'><div class='ch'>Regras do ciclo</div>"
                    "<p>1. Seg, ter, qui, sáb e dom: 3 matérias e 30 questões. Qua e sex (horário reduzido): 2 matérias e 20 questões.</p>"
                    "<p>2. Comece sempre pela mais difícil (Raciocínio Lógico, Português ou Informática).</p>"
                    "<p>3. Antes de cada matéria, revise todos os assuntos dela já vistos.</p>"
                    "<p>4. Depois estude o tópico novo e termine com 10 questões da banca, na mesma matéria.</p>"
                    f"<p>5. Tópicos novos até {FIM_NOVOS:%d/%m/%Y}. Depois, só revisão e questões até a prova. Folgas: 25/12 e 01/01.</p>"
                    "</div>", unsafe_allow_html=True)
    c1, c2 = st.columns([1, 1.15], gap="medium")
    with c1:
        st.markdown("<div class='card-tit'>Pomodoro</div>", unsafe_allow_html=True)
        pomodoro()
    with c2:
        st.markdown("<div class='card-tit'>Registrar tempo de estudo</div>", unsafe_allow_html=True)
        hoje_reg = registros[registros["Data"] == hoje] if len(registros) else registros
        mins_hoje = hoje_reg["Minutos"].sum() if len(hoje_reg) else 0
        st.caption(f"Hoje: **{fmt_h(mins_hoje / 60)}** de {fmt_h(meta / 7)}")
        registrar_estudo(topicos, "rotina")


# ═════════════ Estudos ═════════════
def pagina_editais():
    cabecalho("Estudos", "Editais e trilhas", "O edital de cada cargo, com status, revisões e questões de cada tópico.")
    if st.session_state.get("ed_cargo") not in CONCURSOS:
        st.session_state.ed_cargo = next(iter(CONCURSOS))
    cargo = st.segmented_control("Cargo", list(CONCURSOS), key="ed_cargo",
                                 format_func=lambda c: f"{CONCURSOS[c]['icone']} {c}") or next(iter(CONCURSOS))
    df_c = topicos[topicos[cargo]]
    mats = ["Todas"] + list(dict.fromkeys(df_c["Matéria"]))
    mat = st.selectbox("Matéria", mats, key=f"ed_mat_{cargo}")
    st.session_state.materia_sel = None if mat == "Todas" else mat
    pagina_concurso(cargo, titulo=False)


def pagina_simulados():
    cabecalho("Estudos", "Provas e simulados", "Registre cada simulado e acompanhe a evolução até a prova.")
    sim = ler_extra(ABA_SIMULADOS)
    if ATIVO == "PMPE":
        opcoes_sim = ["Soldado (60 questões)", "Oficial (70 questões)", "Prova anterior AOCP", "Simulado por matéria"]
    else:
        opcoes_sim = [f"{c} (60 questões)" for c in CONCURSOS] + [f"Prova anterior {BANCA}", "Simulado por matéria"]
    with st.form("novo_sim", clear_on_submit=True):
        c1, c2, c3, c4, c5 = st.columns([1, 1.2, .8, .8, .9])
        d = c1.date_input("Data", hoje, format="DD/MM/YYYY")
        prova = c2.selectbox("Prova", opcoes_sim)
        total = c4.number_input("Questões", 1, 200, 70 if prova.startswith("Oficial") else 60)
        acertos = c3.number_input("Acertos", 0, 200, 0)
        red = c5.number_input("Redação (nota)", 0.0, 40.0, 0.0, .5)
        obs = st.text_input("Observações", placeholder="Ex.: errei muito em Informática; faltou tempo")
        if st.form_submit_button("Salvar simulado", type="primary"):
            if salvar_extra(ABA_SIMULADOS, nova=[d, prova, int(acertos), int(total), red or None, obs]):
                avisar("Simulado salvo ✓", "📝")
                st.rerun()
    if len(sim):
        sim["% Acerto"] = (sim["Acertos"].astype(float) / sim["Questões"].astype(float) * 100).round(1)
        fig = px.line(sim, x="Data", y="% Acerto", color="Prova", markers=True)
        fig.add_hline(y=70, line_dash="dot", line_color="#C98A1B")
        fig.update_layout(showlegend=True)
        st.plotly_chart(estilo(fig, 300, "Evolução nos simulados"), width="stretch", key="sim_graf")
        st.dataframe(sim.drop(columns="linha").sort_values("Data", ascending=False), hide_index=True, width="stretch",
                     column_config={"Data": st.column_config.DateColumn(format="DD/MM/YYYY"),
                                    "% Acerto": st.column_config.NumberColumn(format="%.1f%%")})
    else:
        st.caption("Nenhum simulado registrado ainda.")
    st.markdown("<div class='card'><div class='ch'>Datas sugeridas</div><p>"
                + " · ".join(f"{d:%d/%m}" for d in SIMULADOS_SUGERIDOS)
                + f". Faça no mesmo horário da sua prova, com {'4h30' if ATIVO == 'PMPE' else OUTROS[ATIVO]['duracao']} de duração "
                  f"e sem consulta. {MINIMO}</p></div>", unsafe_allow_html=True)
    busca_prova = {"PMPE": "polícia militar soldado", "PCPE": "polícia civil agente escrivão"}.get(ATIVO, "policial penal")
    c1, c2 = st.columns(2)
    c1.link_button("Provas anteriores no QConcursos", "https://www.google.com/search?q=" +
                   quote_plus(f'site:qconcursos.com provas "{BANCA_NOME}" {busca_prova}'), width="stretch")
    c2.link_button("Provas anteriores no TecConcursos", "https://www.google.com/search?q=" +
                   quote_plus(f'site:tecconcursos.com.br provas "{BANCA_NOME}" {busca_prova}'), width="stretch")


def pagina_erros():
    cabecalho("Estudos", "Caderno de erros", "Anote cada questão errada: o que caiu, por que errou e qual é o certo.")
    err = ler_extra(ABA_ERROS)
    with st.form("novo_erro", clear_on_submit=True):
        c1, c2, c3 = st.columns([1, 1.6, 1])
        mats = list(dict.fromkeys(topicos["Matéria"]))
        mat = c1.selectbox("Matéria", mats)
        sub = topicos[topicos["Matéria"] == mat]
        top = c2.selectbox("Tópico", ["—"] + [f"{r['Cód']} · {str(r['Tópico'])[:55]}" for _, r in sub.iterrows()])
        motivo = c3.selectbox("Por que errei", ["Não sabia o conteúdo", "Confundi conceitos", "Falta de atenção",
                                                "Interpretação do enunciado", "Pegadinha da banca", "Chutei"])
        oque = st.text_input("O que caiu (resumo da questão)")
        certo = st.text_area("O certo é", height=80)
        if st.form_submit_button("Salvar no caderno", type="primary") and oque.strip():
            cod = "" if top == "—" else top.split(" · ")[0]
            if salvar_extra(ABA_ERROS, nova=[hoje, mat, cod, oque.strip(), motivo, certo.strip(), "Não"]):
                avisar("Erro anotado ✓", "📕")
                st.rerun()
    if not len(err):
        st.caption("Seu caderno está vazio. Cada erro anotado vira revisão certeira antes da prova.")
        return
    c1, c2 = st.columns([1, 1.4], gap="medium")
    with c1:
        fig = px.pie(err, names="Por que errei", hole=.6, color_discrete_sequence=px.colors.sequential.Blues_r)
        fig.update_layout(showlegend=True)
        st.plotly_chart(estilo(fig, 300, "Por que você erra"), width="stretch", key="err_pie")
    with c2:
        fig = px.histogram(err, y="Matéria", color_discrete_sequence=["#2F5C8A"])
        fig.update_yaxes(title=None)
        st.plotly_chart(estilo(fig, 300, "Erros por matéria"), width="stretch", key="err_bar")
    so_pend = st.toggle("Mostrar só os que ainda não revisei", value=True)
    vis = err[err["Revisado"] != "Sim"] if so_pend else err
    for _, r in vis.sort_values("Data", ascending=False).iterrows():
        with st.expander(f"{r['Data']:%d/%m} · {r['Matéria']} · {str(r['O que errei'])[:70]}"):
            st.markdown(f"**Tópico:** {r['Cód'] or '—'} · **Motivo:** {r['Por que errei']}")
            st.markdown(f"**O certo é:** {r['O certo é'] or '—'}")
            if r["Revisado"] != "Sim" and st.button("Marcar como revisado", key=f"err_rev_{r['linha']}"):
                if salvar_extra(ABA_ERROS, editar=(int(r["linha"]), "Revisado", "Sim")):
                    st.rerun()


def pagina_anki():
    cabecalho("Estudos", "Anki", "Flashcards dos seus resumos. Primeiro os que você errou ou nunca viu.")
    vistos = st.toggle("Só tópicos que já estudei", value=True)
    base = topicos[topicos["Status"] != "Não Iniciado"] if vistos else topicos
    mats = ["Todas"] + list(dict.fromkeys(base["Matéria"]))
    mat = st.selectbox("Matéria", mats, key="anki_mat")
    if mat != "Todas":
        base = base[base["Matéria"] == mat]
    cartas = [(cod, p, r) for cod in base["Cód"] for p, r in base_estudos.get(cod, {}).get("flashcards", [])]
    if not cartas:
        st.info("Ainda não há flashcards para esses tópicos.")
        return
    hist = ler_extra(ABA_ANKI)
    ultimo = dict(zip(hist["Pergunta"], hist["Resultado"])) if len(hist) else {}
    prio = {"Errei": 0, None: 1, "Difícil": 2, "Fácil": 3}
    cartas.sort(key=lambda c: prio.get(ultimo.get(c[1]), 1))
    idx = st.session_state.get("anki_i", 0) % len(cartas)
    cod, perg, resp = cartas[idx]
    st.caption(f"{len(cartas)} cartões · {sum(1 for c in cartas if ultimo.get(c[1]) == 'Errei')} para refazer")
    st.markdown(f"<div class='flash'><small>{cod} · cartão {idx + 1} de {len(cartas)}</small>{perg}</div>", unsafe_allow_html=True)
    if st.session_state.get("anki_ver"):
        st.markdown(f"<div class='flash' style='margin-top:10px'><small>Resposta</small>{resp}</div>", unsafe_allow_html=True)
        b = st.columns(3)
        for col, res in zip(b, ["Errei", "Difícil", "Fácil"]):
            if col.button(res, width="stretch", key=f"anki_{res}"):
                salvar_extra(ABA_ANKI, nova=[hoje, cod, perg, res])
                st.session_state.anki_i = idx + 1
                st.session_state.anki_ver = False
                st.rerun()
    else:
        st.button("Mostrar resposta", type="primary", width="stretch", on_click=lambda: st.session_state.update(anki_ver=True))
    csv = "\n".join(f'"{p.replace(chr(34), chr(39))}";"{r.replace(chr(34), chr(39))}";"{c}"' for c, p, r in cartas)
    st.download_button("Baixar estes cartões para o app Anki (.csv)", csv, file_name="flashcards_pmpe.csv", mime="text/csv")
    st.caption("No Anki: Arquivo › Importar, escolha o .csv e use ponto e vírgula como separador.")


def pagina_materiais():
    cabecalho("Estudos", "Materiais", "Videoaulas, PDFs do curso e seus links, por tópico.")
    c1, c2 = st.columns([1, 2])
    mats = list(dict.fromkeys(topicos["Matéria"]))
    mat = c1.selectbox("Matéria", mats, key="mat_pg_m")
    sub = topicos[topicos["Matéria"] == mat]
    ident = c2.selectbox("Tópico", list(sub.index), format_func=lambda i: f"{sub.at[i, 'Cód']} · {sub.at[i, 'Tópico']}",
                         key=f"mat_pg_t_{mat}")
    t = topicos.loc[ident]
    materiais(t["Cód"], t["Tópico"])


def pagina_legatus():
    curso = ler_json(ARQ_LEGATUS)
    if ATIVO != "PMPE":
        st.info("O Legatus é um curso para a PMPE. As aulas de assuntos em comum também servem para esta prova.")
    cabecalho("Estudos", "Curso Legatus", "As aulas do curso por módulo. O vídeo abre na Kiwify, com o seu login.")
    if not curso:
        st.info("O arquivo base_estudos/legatus.json não foi encontrado.")
        return
    vistas, escolhidos = legatus_progresso()
    todas = [a for m in curso["modulos"] for a in m["aulas"]]
    feitas = [a for a in todas if a["id"] in vistas]
    st.progress(len(feitas) / len(todas), text=f"{len(feitas)} de {len(todas)} aulas assistidas · "
                f"faltam {fmt_h((sum(a['min'] for a in todas) - sum(a['min'] for a in feitas)) / 60)}")
    st.link_button("Abrir o curso na Kiwify", curso["inicio"])
    for m in curso["modulos"]:
        n = sum(a["id"] in vistas for a in m["aulas"])
        with st.expander(f"{m['nome']} · {n}/{len(m['aulas'])}"):
            da_materia = topicos[topicos["aba"].isin(m["abas"])]
            nomes = dict(zip(da_materia["Cód"], da_materia["Tópico"]))
            for a in m["aulas"]:
                c1, c2 = st.columns([1, 5], vertical_alignment="center")
                viu = c1.checkbox("Vista", value=a["id"] in vistas, key=f"leg_v_{a['id']}")
                c2.link_button(f"▶ {legatus_rotulo(a)}", a["url"], width="stretch")
                if viu != (a["id"] in vistas):
                    salvar_legatus(vistas ^ {a["id"]}, escolhidos)
                    st.rerun()
                alvo = da_materia[da_materia["Cód"].isin([escolhidos.get(a["id"], "")] + a["cods"])]
                for ident, linha in alvo.iterrows():
                    c2.button(f"🧠 🎧 Resumo, mapa e podcast: {linha['Cód']}", key=f"leg_e_{a['id']}_{ident}", on_click=ir,
                              args=("estudar",), kwargs={"estudo_id": ident}, type="tertiary")
                if a["anexos"]:
                    st.caption("📎 PDFs na página da aula: " + "; ".join(a["anexos"]))
                if nomes and not a["cods"]:
                    opcoes = [""] + list(nomes)
                    atual = escolhidos.get(a["id"], "")
                    novo = st.selectbox("Assunto da aula", opcoes, index=opcoes.index(atual) if atual in opcoes else 0,
                                        format_func=lambda c: f"{c} · {nomes[c]}" if c else "Escolher depois de assistir",
                                        key=f"leg_t_{a['id']}")
                    if novo != atual:
                        resto = {k: v for k, v in escolhidos.items() if k != a["id"]}
                        salvar_legatus(vistas, {**resto, a["id"]: novo} if novo else resto)
                        st.rerun()
    st.markdown("#### 📄 PDFs do curso neste computador")
    for p in curso["pdfs"]:
        arq = PASTA_MATERIAIS / p["arquivo"]
        if arq.exists():
            st.download_button(f"⬇️ {arq.stem}", arq.read_bytes(), file_name=arq.name, mime="application/pdf",
                               key=f"leg_pdf_{arq.name}")
        else:
            st.caption(f"{arq.stem}: coloque o arquivo em materiais/LEGATUS para abrir aqui.")


def pagina_comparativo():
    cabecalho("Estudos", "Comparativo", "O que você já viu para cada prova e o que é comum entre elas.")
    quadros = {"PMPE": topicos_pmpe, **{k: topicos_do_concurso(k) for k in OUTROS}}
    pmpe_cods = set(topicos_pmpe["Cód"])
    st.markdown("<div class='card-tit'>As provas, lado a lado</div>", unsafe_allow_html=True)
    lin = []
    for k, df in quadros.items():
        cargos = CONCURSOS_PMPE if k == "PMPE" else OUTROS[k]["cargos"]
        for ch in cargos:
            d = df[df[ch]]
            comuns = int(d["Cód"].isin(pmpe_cods).sum())
            lin.append({"Prova": f"{cargos[ch]['icone']} {ROTULO_CONCURSO[k].split(' ', 1)[1]} · {ch}", "Data": PROVAS_DATAS[k], "Tópicos": len(d),
                        "Em comum com a PMPE": comuns, "Só desta prova em diante": len(d) - comuns,
                        "% visto": round(d["Status"].isin(FEITO).mean() * 100)})
    st.dataframe(pd.DataFrame(lin), hide_index=True, width="stretch", column_config={
        "Data": st.column_config.DateColumn(format="DD/MM/YYYY"),
        "Só desta prova em diante": st.column_config.NumberColumn("Fora da PMPE"),
        "% visto": st.column_config.ProgressColumn(min_value=0, max_value=100, format="%d%%")})
    st.caption("Assunto comum conta uma vez só: ao concluir em uma prova, ele aparece concluído nas outras.")
    linhas = []
    for aba, pesos_ in QUESTOES_PROVA.items():
        df = topicos[topicos["aba"] == aba]
        linhas.append({"Matéria": info_materia(aba)[0], **{f"Questões {c}": q for c, q in zip(CARGOS, pesos_)},
                       "% visto": round(df["Status"].isin(FEITO).mean() * 100 if len(df) else 0)})
    tab = pd.DataFrame(linhas)
    fig = go.Figure()
    for c, cor in zip(CARGOS, ["#7FA9D6", "#253A55"]):
        fig.add_bar(x=tab["Matéria"], y=tab[f"Questões {c}"], name=c, marker_color=cor)
    fig.update_layout(barmode="group", showlegend=True, legend=dict(orientation="h", y=1.12))
    fig.update_xaxes(tickangle=-20, title=None)
    st.plotly_chart(estilo(fig, 340, f"Peso de cada matéria · {ROTULO_CONCURSO[ATIVO]}"), width="stretch", key="cmp_graf")
    if ATIVO != "PMPE":
        st.caption("Estimativa: o edital fixa só o total de cada bloco (20 e 40 questões), e não a divisão por matéria.")
    st.dataframe(tab, hide_index=True, width="stretch",
                 column_config={"% visto": st.column_config.ProgressColumn(min_value=0, max_value=100, format="%d%%")})


# ═════════════ Carreira ═════════════
def pagina_carreira():
    if ATIVO != "PMPE":
        cabecalho("Carreira", "Depois da prova", f"As próximas fases do concurso · {ROTULO_CONCURSO[ATIVO]}")
        st.markdown(f"<div class='card'><div class='ch'>O que vem depois da objetiva</div><p>{OUTROS[ATIVO]['depois']}</p></div>",
                    unsafe_allow_html=True)
        st.dataframe(pd.DataFrame([{"Data": d, "Etapa": e} for d, e in ETAPAS if d > PROVA]), hide_index=True, width="stretch",
                     column_config={"Data": st.column_config.DateColumn(format="DD/MM/YYYY")})
        return
    cabecalho("Carreira", "Plano de carreira", "O caminho depois da aprovação, nos dois cargos.")
    st.markdown("<div class='card-tit'>🪖 Praças (entrada como Soldado)</div><div class='degrau'>"
                + "".join(f"<span>{x}</span>" for x in ["Soldado", "Cabo", "3º Sargento", "2º Sargento", "1º Sargento", "Subtenente"])
                + "</div><div class='card-tit'>⭐ Oficiais (entrada pelo CFO)</div><div class='degrau'>"
                + "".join(f"<span>{x}</span>" for x in ["Cadete (CFO)", "2º Tenente", "1º Tenente", "Capitão", "Major",
                                                        "Tenente-Coronel", "Coronel"])
                + "</div>", unsafe_allow_html=True)
    st.markdown("<div class='card-tit'>Depois da prova objetiva</div>", unsafe_allow_html=True)
    st.dataframe(pd.DataFrame([{"Data": d, "Etapa": e} for d, e in ETAPAS if d > PROVA]), hide_index=True, width="stretch",
                 column_config={"Data": st.column_config.DateColumn(format="DD/MM/YYYY")})
    st.markdown("<div class='card'><div class='ch'>Comece já o TAF</div><p>O teste físico vem poucos meses depois da prova: barra, salto, "
                "natação 50 m, abdominal e corrida de 2.400 m. Treinar 3 vezes por semana desde agora evita correria. "
                "Confira os índices exatos no edital.</p></div>", unsafe_allow_html=True)
    st.caption("Promoções seguem as leis da PMPE (tempo de serviço, cursos e merecimento). Os detalhes não caem no seu recorte.")


def pagina_metas():
    cabecalho("Carreira", "Metas", "Suas metas de horas e de questões, e como está o ritmo.")
    seg = hoje - dt.timedelta(days=hoje.weekday())
    h_sem = registros.loc[registros["Data"] >= seg, "Minutos"].sum() / 60 if len(registros) else 0
    q_sem = int(questoes.loc[questoes["Data"] >= seg, "Questões"].sum()) if len(questoes) else 0
    meta_q_sem = sum(r["Meta de Questões"] for d in (seg + dt.timedelta(days=i) for i in range(7)) for r in ciclo.get(d, []))
    meta_q_sem = meta_q_sem or config["meta_q"] * 7
    vistos = topicos["Status"].isin(FEITO).sum()
    k1, k2, k3 = st.columns(3)
    with k1:
        kpi("Horas nesta semana", fmt_h(h_sem), f"meta {fmt_h(meta)}", h_sem / meta * 100 if meta else 0, "⏱️", "#2F5C8A")
    with k2:
        kpi("Questões nesta semana", f"{q_sem}/{meta_q_sem}", "pelo ciclo", q_sem / meta_q_sem * 100, "❓", "#C98A1B")
    with k3:
        kpi("Recorte visto", f"{vistos}/{len(topicos)}", f"tópicos novos até {FIM_NOVOS:%d/%m}", vistos / len(topicos) * 100,
            "✅", "#3E9A6B")
    st.write("")
    with st.form("metas"):
        c1, c2, c3 = st.columns(3)
        m_h = c1.number_input("Meta semanal de horas", 1.0, 80.0, float(config["meta"]), 0.5, format="%.1f")
        ini = c2.date_input("Início do plano", config["inicio"], format="DD/MM/YYYY")
        m_q = c3.number_input("Meta de questões por dia (dias sem ciclo)", 5, 200, int(config["meta_q"]), 5)
        if st.form_submit_button("Salvar metas", type="primary"):
            if salvar(config={"meta": m_h, "inicio": ini, "meta_q": m_q}):
                avisar("Metas salvas ✓", "🎯")
                st.rerun()


def pagina_concursos():
    cabecalho("Concursos", "Concursos", "As suas provas, da primeira à última. Escolha uma para a dashboard inteira mudar.")
    atuais = [k for k in ROTULO_CONCURSO if k in provas_escolhidas()]
    novas = st.pills("Quais provas você vai fazer?", list(ROTULO_CONCURSO), selection_mode="multi", default=atuais,
                     format_func=ROTULO_CONCURSO.get, key="provas_sel")
    if novas and set(novas) != set(atuais):
        todas = ler_anotacoes()
        todas["_provas"] = [k for k in ROTULO_CONCURSO if k in novas]
        ARQ_ANOTACOES.write_text(json.dumps(todas, ensure_ascii=False, indent=2), encoding="utf-8")
        enviar_ao_github(ARQ_ANOTACOES)
        st.rerun()
    st.caption("O plano da PCPE e da Polícia Penal pula o que já está nas provas marcadas antes delas.")

    def _ativar(k):
        st.session_state.concurso_ativo = k
        st.session_state.pagina = "inicio"

    for k in ROTULO_CONCURSO:
        df_k = topicos_pmpe if k == "PMPE" else topicos_do_concurso(k)
        cargos = CONCURSOS_PMPE if k == "PMPE" else OUTROS[k]["cargos"]
        banca_k = "Instituto AOCP" if k == "PMPE" else OUTROS[k]["banca"]
        st.markdown(f"<div class='card-tit'>{ROTULO_CONCURSO[k]} · {PROVAS_DATAS[k]:%d/%m/%Y} · faltam {(PROVAS_DATAS[k] - hoje).days} dias</div>",
                    unsafe_allow_html=True)
        cols = st.columns(max(2, len(cargos)), gap="medium")
        for col, (ch, c) in zip(cols, cargos.items()):
            d = df_k[df_k[ch]]
            vagas = f" · {c['vagas']}" if c.get("vagas") else ""
            col.markdown(f"<div class='card'><div class='ch'>{c['icone']} {c['nome']}</div><p>Banca <b>{banca_k}</b> · turno "
                         f"<b>{c['turno']}</b>{vagas}</p><p style='margin-top:8px'>{c['matriz']}</p><p style='margin-top:8px'>"
                         f"{d['Status'].isin(FEITO).sum()} de {len(d)} tópicos vistos.</p></div>", unsafe_allow_html=True)
        if k != "PMPE":
            st.caption(f"{OUTROS[k]['inscricao']} {OUTROS[k]['minimo']} Fonte: {OUTROS[k]['edital']}.")
        if k == ATIVO:
            st.caption("✅ É a prova que está aberta agora na dashboard.")
        else:
            st.button(f"Abrir {ROTULO_CONCURSO[k]}", key=f"conc_abrir_{k}", on_click=_ativar, args=(k,))
    st.markdown(f"<div class='card-tit'>Etapas · {ROTULO_CONCURSO[ATIVO]}</div>", unsafe_allow_html=True)
    st.dataframe(pd.DataFrame([{"Data": d, "Etapa": e, "Situação": "feita" if d < hoje else "próxima"} for d, e in ETAPAS]),
                 hide_index=True, width="stretch", column_config={"Data": st.column_config.DateColumn(format="DD/MM/YYYY")})
    st.caption(PERFIL_BANCA)
    if ATIVO == "PMPE":
        st.link_button("Site do Instituto AOCP", "https://www.institutoaocp.org.br", icon=":material/open_in_new:")
    else:
        st.link_button(OUTROS[ATIVO]["site_nome"], OUTROS[ATIVO]["site"], icon=":material/open_in_new:")


def pagina_relatorios():
    cabecalho("Relatórios", "Relatórios", "Horas, questões e acertos ao longo do tempo.")
    if len(registros):
        r = registros.copy()
        r["Semana"] = [d - dt.timedelta(days=d.weekday()) for d in r["Data"]]
        sem = r.groupby("Semana")["Minutos"].sum().div(60).round(1).reset_index()
        fig = px.bar(sem, x="Semana", y="Minutos", text="Minutos", color_discrete_sequence=["#7FA9D6"])
        fig.add_hline(y=meta, line_dash="dot", line_color="#C98A1B")
        fig.update_yaxes(title="horas")
        st.plotly_chart(estilo(fig, 300, "Horas por semana"), width="stretch", key="rel_h")
    else:
        st.caption("Ainda não há horas registradas.")
    if len(questoes):
        q = questoes.groupby("Data")[["Questões", "Acertos"]].sum().reset_index()
        fig = go.Figure()
        fig.add_bar(x=q["Data"], y=q["Questões"], name="Questões", marker_color="#7FA9D6")
        fig.add_bar(x=q["Data"], y=q["Acertos"], name="Acertos", marker_color="#253A55")
        fig.update_layout(barmode="overlay", showlegend=True)
        st.plotly_chart(estilo(fig, 300, "Questões por dia"), width="stretch", key="rel_q")
    vistos = topicos[topicos["Data Estudada"].notna()].sort_values("Data Estudada")
    if len(vistos):
        acum = vistos.groupby("Data Estudada").size().cumsum().reset_index(name="Tópicos")
        fig = px.area(acum, x="Data Estudada", y="Tópicos", color_discrete_sequence=["#2F5C8A"])
        st.plotly_chart(estilo(fig, 280, "Tópicos estudados (acumulado)"), width="stretch", key="rel_t")
    res = resumo_materias(topicos)[["Matéria", "total", "feitos", "% Concluído", "questoes", "% Acerto"]]
    st.dataframe(res, hide_index=True, width="stretch")
    c1, c2 = st.columns(2)
    c1.download_button("Baixar resumo por matéria (.csv)", res.to_csv(index=False, sep=";").encode("utf-8-sig"),
                       file_name=f"relatorio_{hoje:%Y-%m-%d}.csv", mime="text/csv", width="stretch")
    c2.download_button("Baixar a planilha completa (.xlsx)", ARQ.read_bytes(), file_name=ARQ.name, width="stretch")


def pagina_busca():
    termo = st.session_state.get("busca", "").strip()
    cabecalho("Busca", f"“{termo}”" if termo else "Buscar")
    if not termo:
        st.caption("Digite no campo Buscar do menu.")
        return
    t = termo.lower()
    achados = [i for i, r in topicos.iterrows()
               if t in f"{r['Cód']} {r['Tópico']} {r['MatériaNome']}".lower()
               or t in base_estudos.get(r["Cód"], {}).get("resumo", "").lower()]
    st.caption(f"{len(achados)} tópico(s) encontrado(s)")
    for i in achados[:40]:
        r = topicos.loc[i]
        c1, c2 = st.columns([5, 1])
        c1.markdown(f"<div class='it'><b>{r['Cód']} · {r['Tópico']}</b><small>{r['Matéria']} · {r['Status']}</small></div>",
                    unsafe_allow_html=True)
        c2.button("Abrir", key=f"busca_{i}", on_click=ir, args=("estudar",), kwargs={"estudo_id": i}, width="stretch")


PAGINAS = {
    "estudar": lambda: pagina_estudar(), "resumo_dia": lambda: pagina_resumo_dia(), "revisoes": lambda: pagina_revisoes(),
    "questoes": lambda: pagina_questoes(), "raiox": pagina_raiox, "semana": pagina_semana, "calendario": pagina_calendario,
    "ano": pagina_ano, "rotina": pagina_rotina, "editais": pagina_editais, "simulados": pagina_simulados,
    "erros": pagina_erros, "anki": pagina_anki, "materiais": pagina_materiais, "legatus": pagina_legatus, "comparativo": pagina_comparativo,
    "carreira": pagina_carreira, "metas": pagina_metas, "concursos": pagina_concursos, "relatorios": pagina_relatorios,
    "busca": pagina_busca,
}


if pagina.startswith("conc:"):
    pagina_concurso(pagina.split(":", 1)[1])
elif pagina in PAGINAS:
    PAGINAS[pagina]()
else:
    pagina_inicio()
