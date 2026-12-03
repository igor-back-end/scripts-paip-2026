import pandas as pd
import matplotlib.pyplot as plt
from sklearn.metrics import confusion_matrix, recall_score, roc_auc_score

df = pd.read_excel('Predicao_Individual_PAIP_2026_BI.xlsx', sheet_name='Predicao_Individual_131', engine='openpyxl')
df_hist = df[df['IRA_Individual'].notna()].copy().reset_index(drop=True)

y_ev = (df_hist['Resposta_Evasao_Real'] != 'Não.').astype(int).values
p_ev = df_hist['P_Evasao_Risco_%'].values / 100.0

y_des = (df_hist['IRA_Individual'] <= 7.0).astype(int).values
p_des = df_hist['P_Desempenho_Risco_%'].values / 100.0

y_frq = (df_hist['Frequencia_Media_%'] <= 85.0).astype(int).values
p_frq = df_hist['P_Frequencia_Alerta_%'].values / 100.0

modelos = [
    ('Submodelo 1: Evasão\n(Intenção de Abandono)', y_ev, p_ev),
    ('Submodelo 2: Desempenho\n(IRA ≤ 7,0)', y_des, p_des),
    ('Submodelo 3: Frequência\n(Assiduidade ≤ 85%)', y_frq, p_frq),
]

fig, axes = plt.subplots(1, 3, figsize=(13.5, 4.3), dpi=180)
plt.rcParams['font.sans-serif'] = 'DejaVu Sans'

for ax, (titulo, y_true, y_prob) in zip(axes, modelos):
    y_pred = (y_prob >= 0.50).astype(int)
    cm = confusion_matrix(y_true, y_pred)
    rec = recall_score(y_true, y_pred, zero_division=0) * 100
    auc = roc_auc_score(y_true, y_prob)

    ax.imshow(cm, interpolation='nearest', cmap=plt.cm.Blues, vmin=0, vmax=max(cm.max(), 1))
    ax.set_title(f"{titulo}\n(Recall: {rec:.1f}% | AUC: {auc:.3f})", fontsize=10.5, fontweight='bold', pad=10)

    classes = ['Estável (0)', 'Risco (1)']
    ax.set_xticks([0, 1])
    ax.set_yticks([0, 1])
    ax.set_xticklabels(classes, fontsize=9.5)
    ax.set_yticklabels(classes, fontsize=9.5)
    ax.set_xlabel('Classe Predita (Corte 0,50)', fontsize=9.5, labelpad=6)
    ax.set_ylabel('Classe Real', fontsize=9.5)

    labels_cel = [['VN', 'FP'], ['FN', 'VP']]
    thresh = cm.max() / 2.0
    for i in range(2):
        for j in range(2):
            val = cm[i, j]
            cor_txt = 'white' if val > thresh else '#1a1a1a'
            if i == 1 and j == 0:
                ax.add_patch(plt.Rectangle((j - 0.48, i - 0.48), 0.96, 0.96, fill=False, edgecolor='#C0392B', lw=2.2))
            ax.text(j, i, f"{val}\n({labels_cel[i][j]})", ha='center', va='center',
                    color=cor_txt, fontsize=11, fontweight='bold')

fig.suptitle(f'Matrizes de Confusão Out-of-Fold (StratifiedKFold, k = 5 | n = {len(df_hist)} | Corte = 0,50)',
             fontsize=12, fontweight='bold', y=1.02)
plt.tight_layout()
plt.savefig('matrizes_confusao_paip.png', dpi=300, bbox_inches='tight')
plt.close()
print("Gráfico salvo em matrizes_confusao_paip.png")