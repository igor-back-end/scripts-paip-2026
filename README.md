# Pipeline Preditivo de Vulnerabilidade e Retenção Discente — PAIP (UFC Campus Itapajé)

Repositório oficial dos scripts de extração, modelagem preditiva, auditoria estatística e visualização desenvolvidos no âmbito do **Programa de Acolhimento e Incentivo à Permanência (PAIP)** da **Universidade Federal do Ceará (UFC) — Campus Jardins de Anita (Itapajé)**.

O pipeline integra respostas socioeconômicas/perceptuais coletadas longitudinalmente (`2025.2`, `2026.1` e `2026.2`) aos históricos acadêmicos do SIGAA para calcular o **Score Consolidado de Vulnerabilidade (SV)**, diferenciar **Alerta de Evasão** de **Alerta de Retenção** e estruturar uma base pronta para *Business Intelligence* (BI).

---

## Governança e Privacidade (LGPD)

Por rigor ético e conformidade com a **Lei Geral de Proteção de Dados (LGPD)**, **nenhum dado real de discentes está hospedado neste repositório**. As planilhas `.xlsx` e a pasta `historicos/` contendo os PDFs do SIGAA são bloqueadas automaticamente pelo `.gitignore`.

Para reproduzir o pipeline localmente, é necessário possuir acesso autorizado às bases institucionais e posicioná-las na raiz do projeto conforme a estrutura abaixo.

---

## Estrutura do Projeto

```text
.
├── historicos/                                 # [Local - não versionado] PDFs do SIGAA por curso
│   ├── ADS/                                    # historico_<MATRICULA>.pdf
│   ├── CD/
│   ├── SI/
│   └── Teatro/
├── img/                                        # Gráficos ilustrativos exibidos na documentação
│   ├── evolucao_longitudinal_sankey.png
│   ├── logistica_distancia.png
│   └── matrizes_confusao_paip.png
├── 01_extracao_historicos.py                   # ETL: extração dos PDFs e unificação com o Forms
├── 02_predicao_vulnerabilidade.py              # Random Forest (5-fold OOF) + Score SV + Base BI
├── 03_auditoria_metricas.py                    # Auditoria de classificação e matrizes de confusão
├── 04_correlacao_distancia.py                  # Análise logística: distância/dificuldade vs. evasão
├── 05_evolucao_longitudinal.py                 # Diagrama de Sankey (evolução de respondentes recorrentes)
├── Projeto_PAIP_2026_(respostas).xlsx          # [Local - não versionado] Base bruta do Google Forms
├── requirements.txt                            # Dependências e versões Python
├── .gitignore                                  # Bloqueio de dados sensíveis e arquivos temporários
└── README.md
```

---

## Pré-requisitos e Instalação

O projeto foi desenvolvido e validado em **Python 3.11**.

1. Clone o repositório:
```bash
git clone <URL_DO_REPOSITORIO>
cd <NOME_DA_PASTA>
```

2. (Recomendado) Crie e ative um ambiente virtual:
```bash
python -m venv venv
# Windows:
venv\Scripts\activate
# Linux/macOS:
source venv/bin/activate
```

3. Instale as dependências:
```bash
pip install -r requirements.txt
```

---

## Ordem de Execução do Pipeline

Certifique-se de que a planilha `Projeto_PAIP_2026_(respostas).xlsx` e a pasta `historicos/` (com subpastas `ADS`, `CD`, `SI` e `Teatro`) estejam na raiz do projeto.

| Ordem | Script | Entrada Principal | Saída Gerada |
| :---: | :--- | :--- | :--- |
| **1** | `01_extracao_historicos.py` | `Projeto_PAIP_2026_(respostas).xlsx` + `historicos/` | `Projeto_PAIP_2026_Planilha_1_(Paginas).xlsx` e `Projeto_PAIP_2026_Planilha_2_(Unificada).xlsx` |
| **2** | `02_predicao_vulnerabilidade.py` | `Projeto_PAIP_2026_Planilha_2_(Unificada).xlsx` | `Predicao_Individual_PAIP_2026_BI.xlsx` (3 abas para BI) |
| **3** | `03_auditoria_metricas.py` | `Predicao_Individual_PAIP_2026_BI.xlsx` | `matrizes_confusao_paip.png` |
| **4** | `04_correlacao_distancia.py` | `Projeto_PAIP_2026_(respostas).xlsx` | `logistica_distancia.png` |
| **5** | `05_evolucao_longitudinal.py` | `Projeto_PAIP_2026_Planilha_2_(Unificada).xlsx` | Diagrama de Sankey interativo no navegador (Plotly) |

### Passo a passo no terminal

#### 1. Extração de Históricos do SIGAA e Unificação (ETL)
Lê as respostas do formulário, gera a coluna `Semestre_Resposta`, extrai dos PDFs o `Ano_Ingresso`, `IRA_Individual`, `IRA_Geral`, horas complementares/extensão, frequências por semestre e médias por eixo curricular (via PPC), exportando duas planilhas (uma separada por abas de curso e outra unificada para modelagem).
```bash
python 01_extracao_historicos.py
```

#### 2. Modelagem Preditiva e Geração da Base BI
Realiza higienização e deduplicação cronológica (`201 -> 131` matrículas únicas), aplica codificação ordinal e binarização multi-rótulo, executa validação cruzada estratificada *out-of-fold* (`StratifiedKFold`, k = 5) com *Random Forest* (`n_estimators=100`, `max_depth=5`, `class_weight='balanced'`), calcula o Score de Vulnerabilidade (SV) e classifica os perfis em **Alerta de Evasão** vs. **Alerta de Retenção**.
```bash
python 02_predicao_vulnerabilidade.py
```

A planilha `Predicao_Individual_PAIP_2026_BI.xlsx` é exportada com 3 abas prontas para consumo em BI (Power BI / Looker Studio):
- `Predicao_Individual_131`: tabela fato individual (31 colunas com probabilidades, SV, faixas de risco e dimensões de filtro).
- `Pesos_Evasao_Refinado`: ranking de importância de Gini das variáveis preditoras.
- `Evolucao_Longitudinal_BI`: série agregada por semestre de coleta e curso.

#### 3. Auditoria das Métricas de Classificação
Avalia as predições *out-of-fold* dos três submodelos (`Evasão`, `Desempenho` e `Frequência`), destacando os Falsos Negativos (FN) no corte padrão (`0,50`) e exportando o painel de matrizes de confusão.
```bash
python 03_auditoria_metricas.py
```

#### 4. Análise Logística: Distância e Dificuldade de Deslocamento
Cruza distância residência-campus e dificuldade relatada com a intenção de abandono, evidenciando o ponto de inflexão a partir de 1 km.
```bash
python 04_correlacao_distancia.py
```

#### 5. Evolução Longitudinal da Intenção de Evasão (Sankey)
Filtra os discentes recorrentes (com múltiplas respostas entre `2025.2`, `2026.1` e `2026.2`) e abre no navegador um Diagrama de Sankey interativo mapeando as transições entre a primeira e a última resposta.
```bash
python 05_evolucao_longitudinal.py
```

---

## Exemplos de Resultados Visuais

### Auditoria Estatística — Matrizes de Confusão (*Out-of-Fold*)
![Matrizes de Confusão Out-of-Fold](img/matrizes_confusao_paip.png)

### Análise Logística — Deslocamento vs. Intenção de Evasão
![Análise Logística de Distância](img/logistica_distancia.png)

### Evolução Longitudinal — Intenção de Evasão (Sankey)
![Evolução Longitudinal da Intenção de Evasão](img/evolucao_longitudinal_sankey.png)

---

## Autor

**Francisco Igor Lima Matos da Silva**  
Bolsista PAIP — Análise e Desenvolvimento de Sistemas (ADS)  
Universidade Federal do Ceará (UFC) — Campus Jardins de Anita, Itapajé