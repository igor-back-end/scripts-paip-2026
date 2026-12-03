import pandas as pd
import plotly.graph_objects as go

arquivo = 'Projeto_PAIP_2026_Planilha_2_(Unificada).xlsx'
col_mat = 'Matrícula (somente números)'
col_semestre = 'Semestre_Resposta'
col_alvo = 'Você já considerou abandonar o curso?'

try:
    df = pd.read_excel(arquivo, engine='openpyxl')
except FileNotFoundError:
    print(f"Erro: Arquivo '{arquivo}' não encontrado na pasta.")
    raise SystemExit

contagem_matriculas = df[col_mat].value_counts()
matriculas_recorrentes = contagem_matriculas[contagem_matriculas > 1].index

df_recorrentes = df[df[col_mat].isin(matriculas_recorrentes)].copy()

if df_recorrentes.empty:
    print("Nenhum aluno com múltiplas respostas foi encontrado.")
    raise SystemExit

df_recorrentes = df_recorrentes.sort_values(by=[col_mat, col_semestre])

origens = []
destinos = []

for _, group in df_recorrentes.groupby(col_mat):
    primeiro_status = group.iloc[0][col_alvo]
    ultimo_status = group.iloc[-1][col_alvo]

    origens.append(f"{primeiro_status} (Início)")
    destinos.append(f"{ultimo_status} (Atual)")

transicoes = pd.DataFrame({'Origem': origens, 'Destino': destinos})
transicoes_agrupadas = transicoes.value_counts().reset_index(name='Quantidade')

todos_nos = list(set(transicoes_agrupadas['Origem']).union(set(transicoes_agrupadas['Destino'])))
mapa_nos = {nome: i for i, nome in enumerate(todos_nos)}

fontes = transicoes_agrupadas['Origem'].map(mapa_nos).tolist()
alvos = transicoes_agrupadas['Destino'].map(mapa_nos).tolist()
valores = transicoes_agrupadas['Quantidade'].tolist()

labels_com_valores = []
cores_nos = []

for no in todos_nos:
    if "(Início)" in no:
        total = transicoes_agrupadas[transicoes_agrupadas['Origem'] == no]['Quantidade'].sum()
    else:
        total = transicoes_agrupadas[transicoes_agrupadas['Destino'] == no]['Quantidade'].sum()

    labels_com_valores.append(f"{no} - {total}")

    if "Não" in no:
        cores_nos.append("#4CAF50")
    elif "várias vezes" in no:
        cores_nos.append("#F44336")
    else:
        cores_nos.append("#FF9800")

fig = go.Figure(data=[go.Sankey(
    node=dict(
        pad=20,
        thickness=30,
        line=dict(color="black", width=0.5),
        label=labels_com_valores,
        color=cores_nos
    ),
    link=dict(
        source=fontes,
        target=alvos,
        value=valores,
        color="rgba(150, 150, 150, 0.3)"
    )
)])

fig.update_layout(
    title_text="Análise Longitudinal: Evolução da Intenção de Evasão",
    font_size=14,
    width=900,
    height=600
)

fig.show()