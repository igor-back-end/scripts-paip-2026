import textwrap
import warnings
import matplotlib.pyplot as plt
import pandas as pd

warnings.filterwarnings("ignore")

nome_arquivo = 'Projeto_PAIP_2026_(respostas).xlsx'
try:
    df_original = pd.read_excel(nome_arquivo, engine='openpyxl')
    df_original.columns = df_original.columns.str.strip()
except Exception as e:
    print(f"Erro ao carregar a planilha: {e}")
    raise SystemExit

coluna_alvo = 'Você já considerou abandonar o curso?'
coluna_distancia = 'Qual a distância percorrida da sua casa até o campus?'
coluna_dificuldade = 'Qual o nível de dificuldade você considera ter para ir até o campus da UFC?'

colunas_presentes = [col for col in [coluna_distancia, coluna_dificuldade, coluna_alvo] if col in df_original.columns]
df_ia = df_original[colunas_presentes].copy()

df_ia = df_ia.dropna(subset=[coluna_alvo])
df_ia = df_ia.fillna('Não Informado')

mapeamento_distancia = {
    'Mais de 10km.': 'Entre 5km e 25km.',
    'Mais de 10km': 'Entre 5km e 25km.',
    'Entre 5km e 10km.': 'Entre 5km e 25km.',
    'Entre 5km e 10km': 'Entre 5km e 25km.'
}
df_ia[coluna_distancia] = df_ia[coluna_distancia].replace(mapeamento_distancia)

ordem_alvo = ['Não.', 'Sim, alguma vez.', 'Sim, várias vezes.']
ordem_presente = [cat for cat in ordem_alvo if cat in df_ia[coluna_alvo].unique()]

fig, axes = plt.subplots(1, 2, figsize=(22, 9), dpi=150)

variaveis_logisticas = [coluna_distancia, coluna_dificuldade]
titulos = ['Impacto do Deslocamento: Distância', 'Impacto do Deslocamento: Dificuldade Relatada']
cores_alvo = ['#2c3e50', '#e67e22', '#e74c3c']

for i, coluna in enumerate(variaveis_logisticas):
    if coluna not in df_ia.columns:
        print(f"Aviso: Coluna '{coluna}' não encontrada na base.")
        continue

    tabela_cruzada = pd.crosstab(df_ia[coluna], df_ia[coluna_alvo], normalize='index')

    if tabela_cruzada.empty:
        continue

    for col_faltante in ordem_presente:
        if col_faltante not in tabela_cruzada.columns:
            tabela_cruzada[col_faltante] = 0.0

    tabela_cruzada = tabela_cruzada[ordem_presente].astype(float)

    if coluna == coluna_distancia:
        ordem_x = ['Menos de 1km.', 'Entre 1km e 5km.', 'Entre 5km e 25km.', 'Mais de 25km.']
        ordem_x_presente = [cat for cat in ordem_x if cat in tabela_cruzada.index]
        tabela_cruzada = tabela_cruzada.reindex(ordem_x_presente)

    elif coluna == coluna_dificuldade:
        ordem_x = ['Muito fácil.', 'Pouco fácil.', 'Regular.', 'Pouco difícil.', 'Muito difícil.']
        ordem_x_presente = [cat for cat in ordem_x if cat in tabela_cruzada.index]
        tabela_cruzada = tabela_cruzada.reindex(ordem_x_presente)

    ax = tabela_cruzada.plot(
        kind='bar',
        stacked=True,
        ax=axes[i],
        color=cores_alvo[:len(tabela_cruzada.columns)],
        edgecolor='white',
        width=0.75
    )

    nomes_x = [textwrap.fill(str(label.get_text()), width=20) for label in ax.get_xticklabels()]
    ax.set_xticklabels(nomes_x, rotation=0, fontsize=12, fontweight='500')

    ax.set_xlabel('')
    if i == 0:
        ax.set_ylabel('Proporção de Alunos (%)', fontsize=12, fontweight='bold')
    else:
        ax.set_ylabel('')
    ax.spines['top'].set_visible(False)
    ax.spines['right'].set_visible(False)
    ax.spines['left'].set_visible(False)
    ax.set_yticklabels(['0%', '20%', '40%', '60%', '80%', '100%'])

    for p in ax.patches:
        largura, altura = p.get_width(), p.get_height()
        x, y = p.get_xy()

        if altura >= 0.01:
            ax.text(
                x + largura / 2,
                y + altura / 2,
                f'{altura * 100:.1f}%',
                horizontalalignment='center',
                verticalalignment='center',
                color='white',
                fontsize=11,
                fontweight='bold'
            )

    ax.set_title(titulos[i], fontsize=18, fontweight='bold', pad=20)

    if i == 1:
        rotulos_legenda = [r.replace('.', '') for r in ordem_presente]
        ax.legend(
            rotulos_legenda,
            title='Considerou Abandonar?',
            bbox_to_anchor=(1.05, 1),
            loc='upper left',
            fontsize=12,
            title_fontsize=13
        )
    elif ax.get_legend():
        ax.get_legend().remove()

plt.suptitle('Análise Logística - Desgaste Físico vs Retenção Estudantil', fontsize=24, fontweight='bold', y=1.05)
plt.tight_layout()

nome_imagem = "logistica_distancia.png"
plt.savefig(nome_imagem, dpi=300, bbox_inches='tight')
plt.close()

print("\n✅ SUCESSO! Gráfico gerado corretamente.")