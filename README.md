# Dados de Pesquisa — Atuação Institucional sobre Atividades Informacionais (Igreja Católica, 600–2026)

Repositório de dados documentais do artigo:

> ***"Formas de atuação institucional sobre atividades informacionais: proposta de um instrumento de análise documental aplicado ao caso da Igreja Católica"***
>
> **Autoria:** `[Autoria omitida para avaliação cega]`

Este repositório reúne todas as versões da matriz de análise documental produzidas ao longo do desenvolvimento do artigo — em formato original **Excel (`.xlsx`)** e em formato aberto **JSON (`.json`)** — permitindo ao leitor e aos avaliadores acompanhar, etapa por etapa, a construção do instrumento analítico, as correções de inconsistências, as respostas às ressalvas de orientação e a conferência das fontes primárias.

---

## Acesso rápido à versão mais recente

Se o seu objetivo é consultar diretamente os dados finais utilizados no artigo, utilize a revisão mais recente (`v4`, de **06/12/2026**):

- **Planilha consolidada (XLSX):** [`xlsx/Matriz_documental_consolidada_06-12-26_v4.xlsx`](xlsx/Matriz_documental_consolidada_06-12-26_v4.xlsx)
- **Dados estruturados (JSON):** [`json/Matriz_documental_consolidada_06-12-26_v4.json`](json/Matriz_documental_consolidada_06-12-26_v4.json)
- **Índice cronológico de todas as versões (JSON):** [`json/catalogo_versoes.json`](json/catalogo_versoes.json)

---

## Estrutura do repositório

```text
.
├── README.md                                            # Apresentação do acervo, metodologia e histórico
├── .gitignore                                           # Regras de exclusão para arquivos temporários
├── xlsx/                                                # Planilhas originais por etapa e data (9 arquivos)
│   ├── Etapa2_Matriz_reclassificada_23-11-26.xlsx
│   ├── Etapa2_Matriz_reclassificada_03-12-26.xlsx
│   ├── Etapa2_Matriz_reclassificada_v2_24-11-26.xlsx
│   ├── Etapa2_Matriz_reclassificada_v3_25-11-26.xlsx
│   ├── Matriz_documental_consolidada_03-12-26.xlsx
│   ├── Matriz_documental_consolidada_06-12-26_v1.xlsx
│   ├── Matriz_documental_consolidada_03-12-26_v2.xlsx
│   ├── Matriz_documental_consolidada_06-12-26_v3.xlsx
│   └── Matriz_documental_consolidada_06-12-26_v4.xlsx
├── json/                                                # Conversão 1:1 das planilhas + catálogo cronológico
│   ├── catalogo_versoes.json
│   ├── Etapa2_Matriz_reclassificada_23-11-26.json
│   ├── Etapa2_Matriz_reclassificada_03-12-26.json
│   ├── Etapa2_Matriz_reclassificada_v2_24-11-26.json
│   ├── Etapa2_Matriz_reclassificada_v3_25-11-26.json
│   ├── Matriz_documental_consolidada_03-12-26.json
│   ├── Matriz_documental_consolidada_06-12-26_v1.json
│   ├── Matriz_documental_consolidada_03-12-26_v2.json
│   ├── Matriz_documental_consolidada_06-12-26_v3.json
│   └── Matriz_documental_consolidada_06-12-26_v4.json
└── scripts/
    └── converter_xlsx_para_json.py                      # Script reprodutível de conversão XLSX → JSON
```

---

## Evolução cronológica dos arquivos

As datas presentes nos arquivos e nos metadados internos das planilhas refletem o percurso iterativo de construção, crítica e refinamento do instrumento de análise documental.

> **Antecedentes documentados na aba `Histórico`:** Antes dos arquivos da Etapa 2 aqui reunidos, houve uma **Versão Inicial (16/11/2026)** com 13 documentos e 31 classificações (6 firmes, 15 prováveis, 10 duvidosas) — na qual a *legitimação* ainda ocupava o eixo da cadeia informacional — e a **Etapa 1 (23/11/2026)**, que definiu os critérios `C1–C4`, eliminou o critério de alcance universal e excluiu 4 documentos por pertinência informacional insuficiente (`C2`).

### Mapa cronológico das 9 versões arquivadas

| Ordem | Data real | Fase / Versão | Planilha (XLSX) | Dados (JSON) | Abas | Classif. | Síntese da evolução |
| :---: | :---: | :--- | :--- | :--- | :---: | :---: | :--- |
| **1** | 23/11/2026 | Etapa 2 — v1 | [`Etapa2_Matriz_reclassificada_23-11-26.xlsx`](xlsx/Etapa2_Matriz_reclassificada_23-11-26.xlsx) | [`.json`](json/Etapa2_Matriz_reclassificada_23-11-26.json) | 4 | 25 | Primeira reclassificação com o novo quadro analítico (9 documentos; legitimação fora dos eixos). |
| **2** | 23/11/2026\* | Etapa 2 — v1 (cópia) | [`Etapa2_Matriz_reclassificada_03-12-26.xlsx`](xlsx/Etapa2_Matriz_reclassificada_03-12-26.xlsx) | [`.json`](json/Etapa2_Matriz_reclassificada_03-12-26.json) | 4 | 25 | Cópia arquivística idêntica à v1 de 23/11/2026 (salva/exportada em 03/12/2026). |
| **3** | 24/11/2026 | Etapa 2 — v2 | [`Etapa2_Matriz_reclassificada_v2_24-11-26.xlsx`](xlsx/Etapa2_Matriz_reclassificada_v2_24-11-26.xlsx) | [`.json`](json/Etapa2_Matriz_reclassificada_v2_24-11-26.json) | 8 | 32 | Atende às ressalvas do orientador: exclui 4 trechos não informacionais, inclui 11 novos trechos e testa 5 categorias de legitimação. |
| **4** | 25/11/2026 | Etapa 2 — v3 | [`Etapa2_Matriz_reclassificada_v3_25-11-26.xlsx`](xlsx/Etapa2_Matriz_reclassificada_v3_25-11-26.xlsx) | [`.json`](json/Etapa2_Matriz_reclassificada_v3_25-11-26.json) | 9 | 32 | Responde às 3 questões do orientador: substitui categorias de legitimação por Sim/Não + linguagem natural, adiciona coluna de destinatários e formaliza `R1–R12`. |
| **5** | 03/12/2026 | Consolidada | [`Matriz_documental_consolidada_03-12-26.xlsx`](xlsx/Matriz_documental_consolidada_03-12-26.xlsx) | [`.json`](json/Matriz_documental_consolidada_03-12-26.json) | 8 | 32 | Consolidação final das 8 abas; renomeia Eixo 2 para *natureza da ação institucional*; revisa `R3` e `R4`; reavalia `07b` e `12j` (Firme → Provável). |
| **6** | 06/12/2026 | Consolidada — rev. v1 | [`Matriz_documental_consolidada_06-12-26_v1.xlsx`](xlsx/Matriz_documental_consolidada_06-12-26_v1.xlsx) | [`.json`](json/Matriz_documental_consolidada_06-12-26_v1.json) | 8 | 32 | Conferência de fontes: registra a versão oficial em português de *Inter Mirifica* (`07a–07d`, `vatican.va`). |
| **7** | 06/12/2026\* | Consolidada — rev. v2 | [`Matriz_documental_consolidada_03-12-26_v2.xlsx`](xlsx/Matriz_documental_consolidada_03-12-26_v2.xlsx) | [`.json`](json/Matriz_documental_consolidada_03-12-26_v2.json) | 8 | 32 | Conferência de fontes: atualiza *Un'ora* de Pio XII (`06a–06e`) para o texto oficial italiano no `vatican.va` e corrige localização de `06e`. |
| **8** | 06/12/2026 | Consolidada — rev. v3 | [`Matriz_documental_consolidada_06-12-26_v3.xlsx`](xlsx/Matriz_documental_consolidada_06-12-26_v3.xlsx) | [`.json`](json/Matriz_documental_consolidada_06-12-26_v3.json) | 8 | 32 | Acrescenta nota metodológica na aba `Corpus` sobre a não inclusão de documentos da Cúria Romana pelo critério `C1`. |
| **9** | 06/12/2026 | **Consolidada — rev. v4 (final)** | [`Matriz_documental_consolidada_06-12-26_v4.xlsx`](xlsx/Matriz_documental_consolidada_06-12-26_v4.xlsx) | [`.json`](json/Matriz_documental_consolidada_06-12-26_v4.json) | 8 | 32 | Substitui traduções intermediárias pelos textos oficiais do `vatican.va` em *Humani Generis* (`05a–05b`, PT), João Paulo II Galileu (`08a–08b`, IT) e Evolução (`09a–09b`, FR). |

*\*Notas sobre datas nos nomes dos arquivos:*
- `Etapa2_Matriz_reclassificada_03-12-26.xlsx` possui data interna de criação em `23/11/2026 13:50:40Z` e conteúdo idêntico a `Etapa2_Matriz_reclassificada_23-11-26.xlsx` (ambos preservados para rastreabilidade completa).
- `Matriz_documental_consolidada_03-12-26_v2.xlsx` possui data interna de modificação em `06/12/2026 11:51:17Z`, incorpora integralmente as alterações de `06-12-26_v1` e antecede imediatamente `06-12-26_v3` (`11:57:21Z`), correspondendo de fato à revisão **v2 de 06/12/2026**.

---

## Detalhamento das correções e reestruturações por etapa

### 1. Reestruturação do quadro analítico — Etapa 2 v1 (`23/11/2026`)
- **Problema corrigido:** Na versão inicial (`16/11/2026`), a categoria *legitimação* concorria com os pontos da cadeia informacional (concentrando 13 das 31 linhas), *regulação* mostrava-se anacrônica fora do período contemporâneo e faltavam categorias para contribuição direta da instituição e para aceitação de autoridade externa.
- **Reestruturação aplicada:**
  - Separação estrita entre **Eixo 1** (*Produção*, *Circulação*, *Apropriação*) e **Eixo 2** (*Controle*, *Disputa*, *Participação*, *Orientação normativa*, *Reconhecimento*).
  - Deslocamento da **Legitimação** para uma dimensão transversal independente.
  - Definição de *Controle* pela obrigatoriedade (e não pela eficácia histórica) e substituição de *Regulação* por *Orientação normativa*.
  - Inclusão da aba `Dificuldades`, mapeando o que foi resolvido e o que permaneceu em aberto (25 classificações).

### 2. Revisão por ressalvas do orientador — Etapa 2 v2 (`24/11/2026`)
- **Problemas corrigidos:**
  - Trechos mantidos apenas por juízo de legitimação, sem relação demonstrada com atividades informacionais.
  - Localização do discurso *Un'ora* de Pio XII (1951) baseada apenas em tradução secundária (EWTN).
- **Reestruturação aplicada:**
  - **Retirada de 4 trechos** (registrados na nova aba `Trechos retirados`): *Syllabus errorum* prop. 80 e *Magnifica Humanitas* §§ 5, 9 e 24.
  - **Inclusão de 11 novos trechos** explicitamente informacionais: 3 no discurso de Pio XII (`06c–06e`, demonstrando pertinência independentemente do *Reconhecimento*) e 8 na encíclica *Magnifica Humanitas* (`12d–12k`: linguagem de IA, respostas prontas, transparência, desinformação, seleção/amplificação de conteúdos, formação e educação), elevando o total para **32 classificações**.
  - Localização dos trechos de Pio XII diretamente no original italiano por seções.
  - Inclusão das abas `Ressalvas do orientador`, `Comparação v1 × v2` e backup da `Matriz v1 (23-11)`.
  - **Resultado de segurança:** 12 firmes (37,5%), 16 prováveis (50,0%), 4 duvidosas (12,5%).

### 3. Formalização metodológica (`R1–R12`) e revisão da legitimação — Etapa 2 v3 (`25/11/2026`)
- **Problemas corrigidos:**
  - **Sobreposição analítica:** Na v2, o teste quantitativo (registrado na nova aba `Legitimação - análise`) provou que *"nega validade (de outros)"* coincidia com *Disputa* em 6 de 6 linhas e *"reconhece validade externa"* coincidia com *Reconhecimento* em 3 de 3 linhas — ou seja, as 5 categorias de legitimação repetiam o eixo dos modos.
  - **Fronteiras conceituais imprecisas:** distinção entre reivindicação de direito e participação efetiva (`07a`), entre afirmação diagnóstica e orientação normativa (`12e`, `12g`), entre recomendação autodirigida e obrigação (`12b`, `12j`), e entre destinatários internos e externos (`03a`, `07b`, `09b`).
  - **Paráfrase indevida:** em `12h`, substituiu-se a paráfrase «é preciso» pelo marcador normativo textual exato «Importa, pois, promover».
- **Reestruturação aplicada:**
  - Abandono das 5 categorias fechadas de legitimação; adoção de marcador binário (`Sim`/`Não`) + caracterização em linguagem natural com evidência textual (`R10`).
  - Criação da **coluna J (`Destinatários e caráter obrigatório`)** aplicada uniformemente a todas as 32 linhas (`R4`).
  - Reclassificação de `07a` (*Inter Mirifica* § 3) e `12g` (*Magnifica Humanitas* § 132) para `Não se enquadra` (`R5`, `R6`).
  - Consolidação de **12 regras metodológicas (`R1–R12`)** na aba `Legenda`.
  - Inclusão das abas `Respostas ao orientador`, `Alterações v2 → v3`, `Legitimação - análise` e backup da `Matriz v2 (24-11)`.
  - **Resultado de segurança:** 17 firmes (53,1%), 13 prováveis (40,6%), 2 duvidosas (6,3%).

### 4. Consolidação para o artigo (`03/12/2026`)
- **Problemas corrigidos:**
  - Necessidade de não atribuir compreensão aos sistemas de IA ao classificar seus resultados (`R3`).
  - Necessidade de evitar que a ausência de sanção explícita fosse tomada automaticamente como ausência de obrigatoriedade (`R4`).
- **Reestruturação aplicada:**
  - Estrutura editorial final com **8 abas**: `Apresentação`, `Corpus`, `Matriz`, `Legenda`, `Síntese`, `Dificuldades`, `Trechos retirados` e `Histórico`.
  - Renomeação do segundo eixo para **Natureza da ação institucional**.
  - Nova redação de `R3` e `R4`, com reavaliação de todas as linhas afetadas: `07b` e `12j` passam de *Firme* para *Provável*; justificativas de destinatários reescritas em `07d`, `09b`, `12b`, `12e`, `12f`, `12h` e `12k` (sem alteração de nenhuma classificação de ponto ou natureza da ação).
  - **Resultado de segurança final:** 15 firmes (46,9%), 15 prováveis (46,9%), 2 duvidosas (6,3%).

### 5. Conferência final de fontes oficiais e notas (`06/12/2026`, revisões `v1` a `v4`)
Sem alterar nenhuma classificação, grau de segurança ou contagem da `Síntese`, quatro revisões incrementais elevaram o rigor documental das fontes conferidas (`R12`):
- **v1 (`06-12-26_v1`):** registro da versão oficial em português de *Inter Mirifica* (`vatican.va`, conferida em 06/12/2026) nas linhas `07a–07d`.
- **v2 (`03-12-26_v2`):** substituição da reprodução em `isidore.co` pelo link oficial italiano no `vatican.va` para o discurso *Un'ora* de Pio XII (`06a–06e`) e correção da localização exata da linha `06e` (seção E, terceiro parágrafo, iniciado por *«D'altra parte»*, em vez de segundo parágrafo).
- **v3 (`06-12-26_v3`):** inclusão de nota na aba `Corpus` explicando por que documentos de organismos da Cúria Romana (*Communio et Progressio*, 1971; *Aetatis Novae*, 1992; *Antiqua et Nova*, 2025) não foram avaliados (critério `C1`: autoria papal ou conciliar).
- **v4 (`06-12-26_v4`):** substituição de traduções intermediárias (inglês/alemão) pelos textos oficiais do `vatican.va` na aba `Matriz`:
  - *Humani Generis* (`05a–05b`): versão oficial em português (substituindo tradução inglesa de DH 3896–3897 em `inters.org`).
  - Discurso de João Paulo II sobre Galileu (`08a–08b`): original oficial em italiano (substituindo tradução alemã da Universidade de Friburgo).
  - Mensagem de João Paulo II sobre evolução (`09a–09b`): original oficial em francês (substituindo tradução inglesa do Vatican Observatory).

---

## O instrumento analítico e resultados consolidados

### Quadro de categorias (versão consolidada)
- **Eixo 1 — Ponto da cadeia informacional:** `Produção`, `Circulação`, `Apropriação`, `Não se enquadra`.
- **Eixo 2 — Natureza da ação institucional:** `Controle`, `Disputa`, `Participação`, `Orientação normativa`, `Reconhecimento`, `Não se enquadra`.
- **Dimensão transversal — Legitimação:** presença de juízo sobre validade de conhecimentos, interpretações ou autoridades (`Sim` / `Não`) + caracterização em linguagem natural com evidência textual.
- **Escala de grau de segurança:** `Firme`, `Provável`, `Duvidosa`.
- **Regras de classificação:** `R1` a `R12` (detalhadas integralmente na aba `Legenda`).

### Matriz cruzada consolidada (32 classificações em 9 documentos)

| Ponto \ Natureza | Controle | Disputa | Participação | Orientação normativa | Reconhecimento | Não se enquadra | **Total** |
| :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: |
| **Produção** | 1 | 2 | 0 | 2 | 0 | 0 | **5** |
| **Circulação** | 2 | 1 | 0 | 6 | 0 | 2 | **11** |
| **Apropriação** | 2 | 5 | 2 | 3 | 3 | 1 | **16** |
| **Não se enquadra** | 0 | 0 | 0 | 0 | 0 | 0 | **0** |
| **Total** | **5** | **8** | **2** | **11** | **3** | **3** | **32** |

- **Juízo de legitimação:** `Sim` em **20** classificações (62,5%) | `Não` em **12** classificações (37,5%).
- **Grau de segurança:** `Firme` **15** (46,9%) | `Provável` **15** (46,9%) | `Duvidosa` **2** (6,3%).

### Corpus documental avaliado (13 documentos → 9 mantidos, 4 excluídos)

| Nº | Documento | Data | Decisão (`C1–C4`) | Classificações |
| :---: | :--- | :---: | :--- | :---: |
| 1 | Gregório Magno. *Carta a Sereno, bispo de Marselha* | 600 | Mantido | 3 |
| 2 | Clemente XIII. *Breve Ut primum* | 03/09/1759 | Mantido | 2 |
| 3 | Pio IX. *Syllabus errorum* (prop. 79) | 08/12/1864 | Mantido (só prop. 79) | 1 |
| 4 | Leão XIII. *Rerum Novarum* | 15/05/1891 | Excluído (`C2`; contexto) | — |
| 5 | Pio XII. *Humani Generis* (§§ 36–37) | 12/08/1950 | Mantido | 2 |
| 6 | Pio XII. *Discurso à Pontifícia Academia das Ciências (Un'ora)* | 22/11/1951 | Mantido | 5 |
| 7 | Concílio Vaticano II. *Inter Mirifica* (§§ 3, 5–6, 12, 14) | 04/12/1963 | Mantido | 4 |
| 8 | João Paulo II. *Discurso à Pontifícia Academia das Ciências (caso Galileu)* | 31/10/1992 | Mantido | 2 |
| 9 | João Paulo II. *Mensagem à Pontifícia Academia das Ciências (evolução)* | 22/10/1996 | Mantido | 2 |
| 10 | João Paulo II. *Fides et Ratio* | 14/09/1998 | Excluído (`C2`) | — |
| 11 | Leão XIV. *Audiência ao Colégio Cardinalício* | 10/05/2025 | Excluído (`C2`; contexto) | — |
| 12 | Leão XIV. *Magnifica Humanitas* (§§ 10, 25, 71, 99, 100, 105, 132, 137, 138, 140) | 15/05/2026 | Mantido | 11 |
| 13 | Leão XIV. *Discurso no Palácio do Eliseu* | 25/09/2026 | Excluído (`C2`) | — |

---

## Formato dos arquivos JSON e reprodutibilidade

Cada arquivo em `json/` corresponde integralmente a uma planilha de `xlsx/` (codificação UTF-8, sem truncamento e com valores numéricos já avaliados das fórmulas do Excel). A estrutura de cada arquivo segue o esquema:

```json
{
  "metadados": {
    "arquivo_origem": "Matriz_documental_consolidada_06-12-26_v4.xlsx",
    "ordem_cronologica": 9,
    "versao_curta": "Consolidada – rev. 06/12 v4 (versão mais recente)",
    "fase": "Revisão final de fontes oficiais (06/12/2026)",
    "data_referencia": "2026-12-06",
    "data_criacao_xlsx": "2026-12-03T22:57:06Z",
    "data_modificacao_xlsx": "2026-12-06T12:01:33Z",
    "total_abas": 8,
    "abas": ["Apresentação", "Corpus", "Matriz", "Legenda", "Síntese", "Dificuldades", "Trechos retirados", "Histórico"],
    "total_classificacoes": 32,
    "resumo_alteracoes": "..."
  },
  "abas": {
    "Matriz": {
      "tipo": "tabela",
      "titulo": "...",
      "subtitulo": "...",
      "colunas": ["Nº doc", "ID", "..."],
      "registros": [{ "Nº doc": 1, "ID": "01a", "...": "..." }]
    }
  }
}
```

### Como regenerar os arquivos JSON

Requer Python 3.10+ e `openpyxl`:

```bash
pip install openpyxl
python scripts/converter_xlsx_para_json.py
```

---

## Limitações metodológicas registradas

Conforme documentado nas abas `Apresentação` e `Dificuldades` das planilhas:

1. **Codificador único:** todas as classificações foram realizadas por uma única pessoa, sem cálculo de concordância entre codificadores.
2. **Desenvolvimento e teste no mesmo corpus:** as categorias e regras `R1–R12` foram refinadas iterativamente a partir das dificuldades observadas no próprio conjunto de nove documentos.
