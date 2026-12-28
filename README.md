# Dashboard de Estudos · PMPE (Soldado e Oficial)

Painel em Streamlit para estudar para o concurso da **PMPE 2026/2027** (Edital 001/2026, banca **Instituto AOCP**, prova em **21/02/2027**): Soldado (manhã) e Oficial QOPM (tarde).

## Como abrir (Windows)
Dentro desta pasta, abra o Prompt de Comando (digite `cmd` na barra de endereço) e rode:

```
pip install -r requirements.txt
streamlit run app.py
```

O primeiro comando só precisa rodar uma vez, ou de novo quando o `requirements.txt` mudar.

## O que tem aqui
- `app.py`: o dashboard "Guia de Estudos" (visual claro, azul e branco). Menu: Início (plano de hoje, semana e próximos marcos), Raio-X, Planejamento (Semana, Calendário, O ano, Minha rotina), Estudos (Editais e trilhas, Revisões, Questões, Provas e simulados, Caderno de erros, Anki, Materiais, Comparativo), Resumo do dia, Carreira (Plano de carreira, Metas), Concursos e Relatórios. Também: Estudar, Resumo do dia, **Questões** (meta por dia e por matéria, com atalhos para QConcursos e TecConcursos), Revisões e uma página para cada cargo.
- `CRONOGRAMA PMPE.xlsx`: o **recorte** de 96 tópicos dos editais (Soldado e Oficial), com data planejada, progresso, revisões e questões. Os tópicos que ficaram de fora estão na aba `Fora_do_Recorte`. O app grava nesta planilha, inclusive as abas Simulados, Caderno_Erros e Anki.
- `cronograma - MATÉRIAS.xlsx`: o ciclo semanal a partir de 03/12/2026 (aba `Ciclo`) e as regras (aba `Regras_do_Ciclo`): 3 matérias por dia em seg, ter, qui, sáb e dom; 2 em qua e sex; o dia sempre começa por Raciocínio Lógico, Português ou Informática; antes de cada matéria, revisar os tópicos já vistos dela; 10 questões por matéria. Folgas em 25/12 e 01/01.
- `base_estudos/`: resumos e flashcards (`<matéria>.md`), palavras-chave e como a AOCP cobra (`analise_banca.md`), videoaulas (`videos.json`) e suas anotações (`anotacoes.json`).
- `base_estudos/legatus.json`: as 55 aulas do curso Legatus (links da Kiwify), ligadas aos tópicos. A página **Curso Legatus** marca as aulas vistas. Os PDFs ficam em `materiais/LEGATUS/`.
- `base_estudos/concursos.json`: **PCPE** (Agente e Escrivão, prova em 07/03/2027) e **Polícia Penal de PE** (prova em 21/03/2027), as duas do Cebraspe: cargos, datas, pesos estimados e tópicos. Troque de prova no topo do menu.
- `base_estudos/progresso_extra.json`: progresso dos tópicos que não estão na planilha da PMPE. É criado sozinho.
- `base_estudos/podcasts/roteiros.txt`: conversas da Ana e do Léo, por tópico (aba **Podcast**, lida pelas vozes do navegador). O **mapa mental** é montado com o resumo ou com as suas anotações.
- `materiais/`: PDFs baixados do curso. Ficam só no computador e não vão para o GitHub (veja `.gitignore`).

Os resumos são material de apoio. Confira sempre na lei seca e no edital (site do Instituto AOCP).
