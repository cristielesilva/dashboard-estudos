# Raciocínio Lógico & Estatística

Formato: cada tópico começa com "## CÓDIGO". Edite à vontade; o app lê este arquivo.

## RLM-01
### Resumo
- **Proposição** é uma frase declarativa que pode ser V ou F. Perguntas, ordens, exclamações e sentenças abertas ("x > 2") não são proposições.
- **Conectivos**: negação (~), conjunção (∧, "e"), disjunção (∨, "ou"), disjunção exclusiva (⊻, "ou... ou"), condicional (→, "se... então") e bicondicional (↔, "se e somente se").
- Na condicional p → q, p é **antecedente** (condição suficiente) e q é **consequente** (condição necessária).
- Nº de linhas da tabela-verdade = **2ⁿ**, onde n é o número de proposições simples.
### Flashcards
- P: "Que horas são?" é proposição?
  R: Não. Frases interrogativas não podem ser julgadas como V ou F.
- P: Em "Se chove, então molha", qual é a condição suficiente?
  R: "Chove" (o antecedente).

## RLM-02
### Resumo
- **E (∧)**: só é V se as duas forem V.
- **OU (∨)**: só é F se as duas forem F.
- **Se... então (→)**: só é F no caso **V → F** ("Vera Fischer").
- **Se e somente se (↔)**: V quando os valores são iguais.
- **Ou... ou (⊻)**: V quando os valores são diferentes.
- **Tautologia**: sempre V (ex.: p ∨ ~p). **Contradição**: sempre F (p ∧ ~p). **Contingência**: às vezes V, às vezes F.
### Flashcards
- P: Quando a condicional p → q é falsa?
  R: Somente quando p é verdadeira e q é falsa.
- P: p ∨ ~p é o quê?
  R: Tautologia (sempre verdadeira).

## RLM-03
### Resumo
- **Argumento** é formado por premissas e conclusão. Ele é **válido** quando, se as premissas forem verdadeiras, a conclusão obrigatoriamente também é.
- Validade depende da **forma**, não da verdade das frases.
- Método prático: considere as premissas verdadeiras e descubra os valores lógicos, começando pela proposição simples ou pela conjunção.
- **Modus ponens**: p → q; p; logo q (válido). **Modus tollens**: p → q; ~q; logo ~p (válido).
- **Falácias comuns**: afirmar o consequente (p → q; q; logo p) e negar o antecedente (p → q; ~p; logo ~q).
### Flashcards
- P: "Se estudo, passo. Passei. Logo, estudei." é válido?
  R: Não. É a falácia de afirmar o consequente.
- P: Um argumento válido pode ter conclusão falsa?
  R: Sim, se alguma premissa for falsa. A validade diz respeito apenas à forma.

## RLM-04
### Resumo
- **De Morgan**: ~(p ∧ q) ≡ ~p ∨ ~q; ~(p ∨ q) ≡ ~p ∧ ~q.
- **Negação da condicional**: ~(p → q) ≡ p ∧ ~q ("mantém a primeira E nega a segunda").
- **Equivalências da condicional**: p → q ≡ ~q → ~p (contrapositiva) ≡ ~p ∨ q ("nega a primeira OU mantém a segunda").
- p ↔ q ≡ (p → q) ∧ (q → p). Negação de p ↔ q é p ⊻ q.
- Dupla negação: ~(~p) ≡ p.
### Flashcards
- P: Negação de "Se estudo, então passo"?
  R: "Estudo e não passo".
- P: Equivalente de "Se chove, então molha" pela contrapositiva?
  R: "Se não molha, então não chove".

## RLM-05
### Resumo
- **Todo A é B**: A está contido em B. **Algum A é B**: há interseção. **Nenhum A é B**: conjuntos disjuntos.
- **Negações**: de "Todo A é B" é "Algum A não é B"; de "Algum A é B" é "Nenhum A é B"; de "Nenhum A é B" é "Algum A é B".
- Quantificador universal ∀ ("para todo") e existencial ∃ ("existe pelo menos um").
- Use **diagramas de Venn** e teste se a conclusão é obrigatória em todos os desenhos possíveis.
### Flashcards
- P: Negação de "Todos os policiais são honestos"?
  R: "Algum (pelo menos um) policial não é honesto".
- P: "Algum A é B" garante que "Algum B é A"?
  R: Sim. A interseção é simétrica.

## RLM-06
### Resumo
- **Princípio multiplicativo**: etapas sucessivas e independentes se multiplicam.
- **Permutação simples**: Pₙ = n! (ordenar todos os elementos).
- **Permutação com repetição**: n! / (a! b! ...), útil em anagramas com letras repetidas.
- **Arranjo** (a ordem importa): A(n,p) = n! / (n − p)!
- **Combinação** (a ordem não importa): C(n,p) = n! / [p! (n − p)!]
- Teste: troque a ordem dos elementos escolhidos. Se mudar o resultado, é arranjo; se não mudar, é combinação.
### Flashcards
- P: Escolher 3 pessoas de 10 para uma comissão sem cargos é arranjo ou combinação?
  R: Combinação: C(10,3) = 120.
- P: Quantos anagramas tem a palavra "ARARA"?
  R: 5! / (3! · 2!) = 10.

## RLM-07
### Resumo
- **P(A) = casos favoráveis / casos possíveis**, com valor entre 0 e 1.
- **Complementar**: P(não A) = 1 − P(A).
- **União**: P(A ∪ B) = P(A) + P(B) − P(A ∩ B).
- **Condicional**: P(A|B) = P(A ∩ B) / P(B).
- **Independentes**: P(A ∩ B) = P(A) · P(B). Use "E" para multiplicar e "OU" para somar quando os eventos são mutuamente exclusivos.
### Flashcards
- P: Probabilidade de sair pelo menos uma cara em 2 lançamentos de moeda?
  R: 1 − P(nenhuma cara) = 1 − 1/4 = 3/4.
- P: Quando dois eventos são independentes?
  R: Quando P(A ∩ B) = P(A) · P(B), ou seja, um não altera a chance do outro.

## EST-01
### Resumo
- **População** é o conjunto total; **amostra** é uma parte dela.
- **Variáveis qualitativas** podem ser nominais ou ordinais. **Variáveis quantitativas** podem ser discretas (contagem) ou contínuas (medida).
- **Tabelas de frequência**: absoluta, relativa (%) e acumulada.
- **Gráficos**: barras e setores (qualitativas), histograma (quantitativa contínua), boxplot (mediana e quartis) e linhas (série temporal).
- **Histograma** mostra a forma da distribuição: simétrica ou assimétrica à direita ou à esquerda.
### Flashcards
- P: Número de filhos é variável de que tipo?
  R: Quantitativa discreta.
- P: O que o boxplot mostra?
  R: Mediana, quartis (Q1 e Q3), amplitude interquartil e possíveis valores atípicos (outliers).

## EST-02
### Resumo
- **Média** é a soma dividida por n e é sensível a valores extremos. **Mediana** é o valor central dos dados ordenados. **Moda** é o valor mais frequente.
- **Amplitude** = máximo − mínimo.
- **Variância**: média dos quadrados dos desvios. A variância amostral divide por (n − 1).
- **Desvio padrão** = √variância, na mesma unidade dos dados.
- **Coeficiente de variação** = desvio padrão / média, usado para comparar dispersões relativas.
- Somar uma constante não altera a variância. Multiplicar por k multiplica o desvio padrão por k e a variância por k².
### Flashcards
- P: Se somarmos 5 a todos os valores, o que acontece com média e desvio padrão?
  R: A média aumenta 5 e o desvio padrão não muda.
- P: Mediana de {3, 7, 1, 9}?
  R: Ordenando (1, 3, 7, 9): (3 + 7)/2 = 5.

## EST-03
### Resumo
- **Variável aleatória** associa um número a cada resultado de um experimento.
- **Discreta**: assume valores contáveis e tem função de probabilidade P(X = x).
- **Contínua**: assume valores num intervalo e tem função densidade, com P(X = x) = 0.
- **Esperança**: E(X) = Σ x·P(x). **Variância**: Var(X) = E(X²) − [E(X)]².
- Distribuições cobradas: **Binomial** (n tentativas, sucesso p: E = np, Var = np(1 − p)), **Poisson** (eventos raros, E = Var = λ) e **Normal** (simétrica, média = mediana = moda).
### Flashcards
- P: Esperança de uma binomial com n = 10 e p = 0,3?
  R: E = np = 3.
- P: Numa variável contínua, quanto vale P(X = 3)?
  R: Zero. A probabilidade é medida em intervalos.

## EST-04
### Resumo
- **Aleatória simples**: todos os elementos têm a mesma chance (sorteio).
- **Sistemática**: escolhe-se de k em k elementos de uma lista, a partir de um início aleatório.
- **Estratificada**: divide a população em estratos homogêneos e sorteia dentro de cada um, muitas vezes de forma proporcional.
- **Por conglomerados**: sorteia grupos inteiros (bairros, turmas), que são heterogêneos internamente.
- Amostragens **não probabilísticas**: por conveniência, por cotas e intencional.
### Flashcards
- P: Diferença entre estratificada e por conglomerados?
  R: Na estratificada, sorteiam-se elementos dentro de cada estrato homogêneo. Por conglomerados, sorteiam-se grupos inteiros, heterogêneos internamente.
- P: Escolher cada 10º nome de uma lista é que amostragem?
  R: Sistemática.

## EST-05
### Resumo
- **H₀** (hipótese nula) x **H₁** (alternativa). **Erro tipo I** é rejeitar H₀ verdadeira (probabilidade α). **Erro tipo II** é não rejeitar H₀ falsa (β).
- **p-valor < α**: rejeita-se H₀.
- **Teste t**: compara médias com variância desconhecida. **Teste F / ANOVA**: compara variâncias ou mais de duas médias.
- **Regressão linear**: y = a + bx. O coeficiente **b** é a inclinação. **R²** mostra a proporção da variação explicada (0 a 1).
- **Correlação de Pearson (r)**: varia de −1 a 1. Correlação não implica causalidade.
### Flashcards
- P: O que é erro tipo I?
  R: Rejeitar a hipótese nula quando ela é verdadeira (probabilidade α, nível de significância).
- P: R² = 0,81 significa?
  R: 81% da variação de y é explicada pelo modelo (|r| = 0,9).

## EST-06
### Resumo
- A **regressão linear simples** ajusta a reta **ŷ = a + b·x** aos pontos, pelo método dos **mínimos quadrados** (minimiza a soma dos quadrados dos resíduos).
- Inclinação: **b = Cov(x, y) / Var(x)**. Intercepto: **a = ȳ − b·x̄**. A reta sempre passa pelo ponto médio **(x̄, ȳ)**.
- **Coeficiente de correlação r** vai de −1 a 1: perto de ±1 é relação linear forte; perto de 0 é relação linear fraca. O sinal de r é o mesmo de b.
- **Coeficiente de determinação R² = r²**: proporção da variação de y explicada pela reta (ex.: r = 0,8 → R² = 0,64 = 64%).
- **Resíduo** = valor observado − valor previsto. Correlação não prova causalidade.
### Flashcards
- P: Se r = 0,9, quanto vale o coeficiente de determinação?
  R: R² = 0,81, ou seja, 81% da variação de y é explicada pela reta.
- P: Por qual ponto a reta de mínimos quadrados sempre passa?
  R: Pelo ponto médio (x̄, ȳ).

## MAT-01
### Resumo
- **Conjuntos numéricos**: naturais (N), inteiros (Z), racionais (Q, que viram fração), irracionais (raiz de 2, pi) e reais (R).
- **Dízima periódica é racional**: 0,333... = 1/3.
- **Medidas**: comprimento anda de 10 em 10, área de 100 em 100 e volume de 1.000 em 1.000.
- **Volume e capacidade**: 1 m³ = 1.000 litros; 1 dm³ = 1 litro.
- **Tempo não é decimal**: 1,5 h = 1 h 30 min. **Velocidade**: de km/h para m/s, divida por 3,6.
### Flashcards
- P: Quantos litros cabem em 2 m³?
  R: 2.000 litros.
- P: 0,777... é racional ou irracional?
  R: Racional, porque é dízima periódica (7/9).

## MAT-02
### Resumo
- **Razão** é divisão. **Proporção** é a igualdade de duas razões: multiplique em cruz.
- **Divisão proporcional**: some as partes, ache a constante k e multiplique. Se for **inversamente** proporcional, use os inversos (1/2, 1/3...).
- **Regra de três**: na direta, as grandezas crescem juntas; na inversa, uma cresce e a outra diminui (mais agentes, menos dias).
- **Regra de três composta**: compare cada grandeza com a que tem o x, uma de cada vez.
- **Porcentagem**: aumento de 20% = multiplicar por 1,20; desconto de 20% = multiplicar por 0,80. Aumentar e depois descontar 20% **não** volta ao início (dá 96%).
### Flashcards
- P: Um preço sobe 10% e depois cai 10%. Volta ao valor inicial?
  R: Não. 1,10 x 0,90 = 0,99, ou seja, perde 1%.
- P: 6 agentes fazem um serviço em 10 dias. E 12 agentes, no mesmo ritmo?
  R: 5 dias (grandezas inversas).

## MAT-03
### Resumo
- **Equação do 1º grau**: isole o x. **Inequação**: ao multiplicar ou dividir por número **negativo**, o sinal da desigualdade **inverte**.
- **2º grau** (ax² + bx + c = 0): delta = b² − 4ac. Delta positivo dá 2 raízes reais, zero dá 1 raiz (dupla) e negativo não dá raiz real.
- **Soma e produto**: soma = −b/a e produto = c/a.
- **Sistema linear**: use substituição ou adição. Pode ter uma solução, infinitas ou nenhuma.
- **Dica de prova**: chame de x o que a questão pergunta e **teste as alternativas**.
### Flashcards
- P: Em x² − 5x + 6 = 0, quais são as raízes?
  R: 2 e 3 (soma 5, produto 6).
- P: O que acontece com a desigualdade ao dividir por número negativo?
  R: O sinal inverte.

## MAT-04
### Resumo
- **Função**: cada x tem **um único** y. Domínio são os valores de x; imagem são os valores de y.
- **Função afim** (f(x) = ax + b): gráfico é **reta**. Se a é positivo, cresce; se é negativo, decresce. O b é onde corta o eixo y.
- **Função quadrática**: gráfico é **parábola**. Se a é positivo, tem mínimo; se é negativo, tem máximo.
- **Vértice**: xv = −b/2a e yv = −delta/4a. Use em questões de lucro máximo ou custo mínimo.
- **Função exponencial**: cresce se a base é maior que 1 e decresce se a base está entre 0 e 1.
### Flashcards
- P: Em f(x) = −2x + 8, a função cresce ou decresce? Qual a raiz?
  R: Decresce, e a raiz é x = 4.
- P: Onde fica o máximo de uma parábola voltada para baixo?
  R: No vértice.

## MAT-05
### Resumo
- **PA** (progressão aritmética): soma sempre a mesma **razão r**. Termo geral: an = a1 + (n − 1) x r.
- **Soma da PA**: (a1 + an) x n / 2.
- **PG** (progressão geométrica): multiplica sempre pela mesma **razão q**. Termo geral: an = a1 x q elevado a (n − 1).
- **Soma da PG infinita** (razão entre −1 e 1): a1 / (1 − q).
- **Truque**: em três termos seguidos, na PA o do meio é a **média aritmética**; na PG, o quadrado do meio é o **produto** dos vizinhos.
### Flashcards
- P: Qual o 10º termo da PA 3, 7, 11...?
  R: 39 (3 + 9 x 4).
- P: Quanto dá 1 + 1/2 + 1/4 + ... até o infinito?
  R: 2 (soma da PG infinita: 1 / (1 − 1/2)).

## MAT-06
### Resumo
- **Conjuntos**: n(A ou B) = n(A) + n(B) − n(A e B). No diagrama, comece pela **interseção**.
- **Áreas**: retângulo = base x altura; triângulo = base x altura / 2; círculo = pi x r².
- **Pitágoras**: hipotenusa² = soma dos quadrados dos catetos. Decore o 3, 4, 5.
- **Volume**: caixa = comprimento x largura x altura; cilindro = pi x r² x h.
- **Problemas matriciais**: leia linha e coluna com calma. O elemento a23 está na linha 2, coluna 3. Questões de associação (quem é quem) saem com uma **tabela** de sim e não.
### Flashcards
- P: De 50 pessoas, 30 leem A, 25 leem B e 10 leem os dois. Quantas não leem nenhum?
  R: 5 (30 + 25 − 10 = 45).
- P: Um triângulo retângulo tem catetos 6 e 8. Qual a hipotenusa?
  R: 10.
