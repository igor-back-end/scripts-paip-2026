import warnings
import numpy as np
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from sklearn.ensemble import RandomForestClassifier
from sklearn.model_selection import StratifiedKFold, cross_val_predict
from sklearn.metrics import accuracy_score, f1_score, roc_auc_score

warnings.filterwarnings("ignore")

ARQUIVO_ENTRADA = 'Projeto_PAIP_2026_Planilha_2_(Unificada).xlsx'
ARQUIVO_SAIDA = 'Predicao_Individual_PAIP_2026_BI.xlsx'

xls = pd.ExcelFile(ARQUIVO_ENTRADA)
df = pd.read_excel(ARQUIVO_ENTRADA, sheet_name=xls.sheet_names[0], engine='openpyxl')
df.columns = df.columns.str.strip()

df['IRA_Individual'] = pd.to_numeric(df['IRA_Individual'], errors='coerce')
if 'IRA_Geral' in df.columns:
    df['IRA_Geral'] = pd.to_numeric(df['IRA_Geral'], errors='coerce')
else:
    raise ValueError("Coluna 'IRA_Geral' não encontrada! Rode primeiro o script de extração atualizado.")

colunas_freq = [c for c in df.columns if 'Frequencia_Semestre' in c]
for c in colunas_freq:
    df[c] = pd.to_numeric(df[c], errors='coerce')

df_valid = df[df['Ano_Ingresso'].notna() & (df['Ano_Ingresso'].astype(str).str.strip() != '')].copy()
df_valid['Carimbo de data/hora'] = pd.to_datetime(df_valid['Carimbo de data/hora'], dayfirst=True, errors='coerce')
df_valid['Frequencia_Media'] = df_valid[colunas_freq].mean(axis=1)

df_unique = (
    df_valid.sort_values('Carimbo de data/hora')
    .drop_duplicates(subset=['Matrícula (somente números)'], keep='last')
    .reset_index(drop=True)
)

media_ira_curso = df_unique.groupby('Qual o seu curso?')['IRA_Individual'].transform('mean')
dp_ira_curso = df_unique.groupby('Qual o seu curso?')['IRA_Individual'].transform('std')
df_unique['IRA_Geral_Estimado'] = np.clip(
    6.0 + 2.0 * ((df_unique['IRA_Individual'] - media_ira_curso) / dp_ira_curso),
    0.0, 10.0
)

qtd_ira_geral_real = df_unique['IRA_Geral'].notna().sum()
df_unique['IRA_Geral_Modelo'] = df_unique['IRA_Geral'].fillna(df_unique['IRA_Geral_Estimado'])

print(f"Total de alunos únicos válidos carregados: {len(df_unique)}")
print(f"Alunos com IRA_Geral oficial extraído do SIGAA: {qtd_ira_geral_real}")

X_eng = pd.DataFrame(index=df_unique.index)

map_impacto = {'Muito baixo.': 1, 'Baixo.': 2, 'Regular.': 3, 'Alto.': 4, 'Muito alto.': 5}
map_conhec = {'Muito ruim.': 1, 'Ruim.': 2, 'Regular.': 3, 'Bom.': 4, 'Muito bom.': 5}
map_concordo = {
    'Discordo totalmente.': 1, 'Discordo parcialmente.': 2,
    'Não concordo nem discordo.': 3, 'Concordo parcialmente.': 4, 'Concordo totalmente.': 5
}
map_dif_campus = {
    'Muito fácil.': 1, 'Pouco fácil.': 2, 'Regular.': 3,
    'Pouco difícil.': 4, 'Muito difícil.': 5
}
map_dist = {
    'Menos de 1km.': 1,
    'Entre 1km e 5km.': 2,
    'Entre 5km e 10km.': 3, 'Entre 5km e 25km.': 3, 'Mais de 10km.': 3,
    'Mais de 25km.': 4
}
map_vinculos = {
    'Não possuo': 0, 'Sim, poucos': 1, 'Parcialmente.': 1,
    'Sim, regular': 2, 'Sim.': 2, 'Sim, muitos': 3
}
map_semestre = {
    '1º semestre': 1, '2º semestre': 2, '3º semestre': 3, '4º semestre': 4,
    '5º semestre': 5, '6º semestre': 6, '7º semestre ou maior': 7
}

X_eng['Ord_Ensino_Medio'] = df_unique[
    'Como você avalia o impacto do seu desempenho no ensino médio na aprendizagem dos conteúdos da graduação?'
].map(map_impacto)

X_eng['Ord_Base_Matematica'] = df_unique[
    'Como você avalia seus conhecimentos básicos em matemática para compreender os conteúdos da graduação?'
].map(map_conhec)

X_eng['Ord_Base_Portugues'] = df_unique[
    'Como você avalia seus conhecimentos básicos em português para compreender os conteúdos da graduação?'
].map(map_conhec)

X_eng['Ord_Integracao_Social'] = df_unique[
    'Como você avalia o impacto da Integração Social no seu desempenho acadêmico? (Integração Social refere-se ao relacionamento e à participação dos estudantes em atividades coletivas, grupos, eventos e redes de apoio dentro da universidade, que promovem um ambiente de colaboração e pertencimento.)'
].map(map_impacto)

X_eng['Ord_Facilidade_Aulas'] = df_unique[
    'Você sente facilidade para acompanhar as aulas e os conteúdos do curso?'
].map(map_concordo)

X_eng['Ord_Dificuldade_Campus'] = df_unique[
    'Qual o nível de dificuldade você considera ter para ir até o campus da UFC?'
].map(map_dif_campus)

X_eng['Ord_Distancia_Campus'] = df_unique[
    'Qual a distância percorrida da sua casa até o campus?'
].map(map_dist)

X_eng['Ord_Vinculos_Sociais'] = df_unique[
    'Você sente que tem amizades ou vínculos sociais significativos dentro da universidade? Selecione o nível de quantidade de vínculos correspondente'
].map(map_vinculos)

X_eng['Ord_Semestre'] = df_unique['Qual seu semestre?'].map(map_semestre)

s_perm = df_unique['Qual desses fatores mais impacta sua permanência na universidade?'].fillna('').astype(str)
X_eng['Fator_Trabalho'] = s_perm.str.contains('trabalho/estudo', case=False).astype(int)
X_eng['Fator_Financeiro'] = s_perm.str.contains('financeiras', case=False).astype(int)
X_eng['Fator_Saude'] = s_perm.str.contains('saúde', case=False).astype(int)
X_eng['Fator_Distancia'] = s_perm.str.contains('distante|transporte', case=False).astype(int)
X_eng['Qtd_Fatores_Permanencia'] = X_eng[
    ['Fator_Trabalho', 'Fator_Financeiro', 'Fator_Saude', 'Fator_Distancia']
].sum(axis=1)

s_fin = df_unique['Quais dessas questões mais impactam sua vida financeira como estudante?'].fillna('').astype(str)
X_eng['Fin_Moradia'] = s_fin.str.contains('moradia', case=False).astype(int)
X_eng['Fin_Transporte'] = s_fin.str.contains('transporte', case=False).astype(int)
X_eng['Fin_Alimentacao'] = s_fin.str.contains('alimentação', case=False).astype(int)
X_eng['Fin_Equipamentos'] = s_fin.str.contains('equipamentos', case=False).astype(int)
X_eng['Fin_Estagio_BaixaRem'] = s_fin.str.contains('estágio|remuneração', case=False).astype(int)
X_eng['Qtd_Pressoes_Financeiras'] = X_eng[
    ['Fin_Moradia', 'Fin_Transporte', 'Fin_Alimentacao', 'Fin_Equipamentos', 'Fin_Estagio_BaixaRem']
].sum(axis=1)

s_traj = df_unique['Quais são as principais dificuldades que você enfrenta no trajeto até o campus?'].fillna('').astype(str)
X_eng['Trajeto_FaltaTransporte'] = s_traj.str.contains('falta de transporte', case=False).astype(int)
X_eng['Trajeto_Custo'] = s_traj.str.contains('gastos elevados', case=False).astype(int)
X_eng['Trajeto_Inseguranca'] = s_traj.str.contains('insegurança', case=False).astype(int)
X_eng['Trajeto_Distancia'] = s_traj.str.contains('longa distância', case=False).astype(int)
X_eng['Qtd_Dificuldades_Trajeto'] = X_eng[
    ['Trajeto_FaltaTransporte', 'Trajeto_Custo', 'Trajeto_Inseguranca', 'Trajeto_Distancia']
].sum(axis=1)

X_eng['IRA_Individual'] = df_unique['IRA_Individual']
X_eng['IRA_Geral'] = df_unique['IRA_Geral_Modelo']
X_eng['IRA_Geral_Estimado'] = df_unique['IRA_Geral_Estimado']
X_eng['Frequencia_Media'] = df_unique['Frequencia_Media']

mask_hist = df_unique['IRA_Individual'].notna()
mask_calouros = ~mask_hist
cols_academicas = ['IRA_Individual', 'IRA_Geral', 'IRA_Geral_Estimado', 'Frequencia_Media']
features_form = [c for c in X_eng.columns if c not in cols_academicas]

y_evasao = df_unique.loc[mask_hist, 'Você já considerou abandonar o curso?'].map({
    'Não.': 0, 'Sim, alguma vez.': 1, 'Sim, várias vezes.': 2
}).values
y_evasao_bin = (y_evasao > 0).astype(int)

cv = StratifiedKFold(n_splits=5, shuffle=True, random_state=42)
rf_params = dict(n_estimators=100, max_depth=5, random_state=42, class_weight='balanced')

print("\n=== BENCHMARK DE MODELOS DE EVASÃO (5-FOLD OUT-OF-FOLD) ===")
cenarios = {
    '1. Apenas IRA_Individual (original)': features_form + ['IRA_Individual', 'Frequencia_Media'],
    '2. Apenas IRA_Geral (SIGAA)': features_form + ['IRA_Geral', 'Frequencia_Media'],
    '3. IRA_Individual + IRA_Geral (SIGAA)': features_form + ['IRA_Individual', 'IRA_Geral', 'Frequencia_Media'],
    '4. IRA_Individual + IRA_Geral_Estimado': features_form + ['IRA_Individual', 'IRA_Geral_Estimado', 'Frequencia_Media'],
}
for nome, cols in cenarios.items():
    X_tmp = X_eng.loc[mask_hist, cols]
    proba = cross_val_predict(RandomForestClassifier(**rf_params), X_tmp, y_evasao, cv=cv, method='predict_proba')
    preds = np.argmax(proba, axis=1)
    auc = roc_auc_score(y_evasao_bin, proba[:, 1] + proba[:, 2])
    acc = accuracy_score(y_evasao, preds)
    f1 = f1_score(y_evasao, preds, average='macro')
    print(f"  {nome:40s} | ROC-AUC: {auc:.3f} | Acurácia: {acc:.3f} | F1-Macro: {f1:.3f}")

y_desemp = pd.cut(
    df_unique.loc[mask_hist, 'IRA_Individual'],
    bins=[-np.inf, 5.0, 7.0, np.inf],
    labels=[2, 1, 0]
).astype(int).values

y_freq = (df_unique.loc[mask_hist, 'Frequencia_Media'] <= 85.0).astype(int).values

X_ev = X_eng.loc[mask_hist, features_form + ['IRA_Individual', 'IRA_Geral', 'Frequencia_Media']]
rf_ev = RandomForestClassifier(**rf_params)
proba_ev = cross_val_predict(rf_ev, X_ev, y_evasao, cv=cv, method='predict_proba')
p_ev_risco_total = (proba_ev[:, 1] + proba_ev[:, 2]) * 100
p_ev_alto = proba_ev[:, 2] * 100

rf_ev.fit(X_ev, y_evasao)
imp_ev = pd.Series(rf_ev.feature_importances_ * 100, index=X_ev.columns).sort_values(ascending=False)

X_des = X_eng.loc[mask_hist, features_form + ['Frequencia_Media']]
rf_des = RandomForestClassifier(**rf_params)
proba_des = cross_val_predict(rf_des, X_des, y_desemp, cv=cv, method='predict_proba')
p_des_alto = proba_des[:, 2] * 100
p_des_risco_total = (proba_des[:, 1] + proba_des[:, 2]) * 100

X_frq = X_eng.loc[mask_hist, features_form + ['IRA_Individual', 'IRA_Geral']]
rf_frq = RandomForestClassifier(**rf_params)
proba_frq = cross_val_predict(rf_frq, X_frq, y_freq, cv=cv, method='predict_proba')
p_frq_alerta = proba_frq[:, 1] * 100

res = pd.DataFrame({
    'Matrícula': df_unique['Matrícula (somente números)'],
    'Curso': df_unique['Qual o seu curso?'],
    'Ano_Ingresso': df_unique['Ano_Ingresso'],
    'Semestre_Atual': df_unique['Qual seu semestre?'],
    'Semestre_Num': X_eng['Ord_Semestre'],
    'Semestre_Ultima_Resposta': df_unique['Semestre_Resposta'],
    'Perfil_Dados': np.where(mask_hist, 'Completo (Histórico + Form)', 'Calouro 2026.2 (Apenas Form)'),
    'IRA_Individual': df_unique['IRA_Individual'].round(2),
    'IRA_Geral': df_unique['IRA_Geral_Modelo'].round(2),
    'Frequencia_Media_%': df_unique['Frequencia_Media'].round(2),
    'Resposta_Evasao_Real': df_unique['Você já considerou abandonar o curso?']
})

res.loc[mask_hist, 'P_Evasao_Risco_%'] = np.round(p_ev_risco_total, 1)
res.loc[mask_hist, 'P_Evasao_Alto_Risco_%'] = np.round(p_ev_alto, 1)
res.loc[mask_hist, 'P_Desempenho_Risco_%'] = np.round(p_des_risco_total, 1)
res.loc[mask_hist, 'P_Desempenho_Alto_Risco_%'] = np.round(p_des_alto, 1)
res.loc[mask_hist, 'P_Frequencia_Alerta_%'] = np.round(p_frq_alerta, 1)

if mask_calouros.any():
    rf_ev_cal = RandomForestClassifier(**rf_params).fit(X_eng.loc[mask_hist, features_form], y_evasao)
    rf_des_cal = RandomForestClassifier(**rf_params).fit(X_eng.loc[mask_hist, features_form], y_desemp)
    rf_frq_cal = RandomForestClassifier(**rf_params).fit(X_eng.loc[mask_hist, features_form], y_freq)

    X_cal = X_eng.loc[mask_calouros, features_form]
    p_ev_cal = rf_ev_cal.predict_proba(X_cal)
    p_des_cal = rf_des_cal.predict_proba(X_cal)
    p_frq_cal = rf_frq_cal.predict_proba(X_cal)

    res.loc[mask_calouros, 'P_Evasao_Risco_%'] = np.round((p_ev_cal[:, 1] + p_ev_cal[:, 2]) * 100, 1)
    res.loc[mask_calouros, 'P_Evasao_Alto_Risco_%'] = np.round(p_ev_cal[:, 2] * 100, 1)
    res.loc[mask_calouros, 'P_Desempenho_Risco_%'] = np.round((p_des_cal[:, 1] + p_des_cal[:, 2]) * 100, 1)
    res.loc[mask_calouros, 'P_Desempenho_Alto_Risco_%'] = np.round(p_des_cal[:, 2] * 100, 1)
    res.loc[mask_calouros, 'P_Frequencia_Alerta_%'] = np.round(p_frq_cal[:, 1] * 100, 1)

res['Score_Vulnerabilidade'] = np.round(
    0.50 * res['P_Evasao_Risco_%'] +
    0.30 * res['P_Desempenho_Risco_%'] +
    0.20 * res['P_Frequencia_Alerta_%'],
    1
)

def classificar_alerta(row):
    sv = row['Score_Vulnerabilidade']
    p_des = row['P_Desempenho_Risco_%']
    p_frq = row['P_Frequencia_Alerta_%']
    freq_real = row['Frequencia_Media_%']
    ira_g = row['IRA_Geral']

    alta_frequencia = (pd.isna(freq_real) or freq_real >= 85.0) and (p_frq < 15.0)
    baixo_desempenho = (p_des >= 40.0) or (pd.notna(ira_g) and ira_g < 5.0)

    if sv >= 65.0:
        return 'Crítico - Evasão (Prioridade I)'
    elif sv >= 35.0:
        if baixo_desempenho and alta_frequencia:
            return 'Alerta de Retenção (Prioridade II - Pedagógico)'
        return 'Alerta de Evasão (Prioridade II - Permanência)'
    else:
        return 'Estável (Prioridade III)'

res['Nivel_Prioridade'] = res.apply(classificar_alerta, axis=1)

res['Faixa_Risco_Evasao'] = pd.cut(
    res['P_Evasao_Risco_%'], bins=[-np.inf, 35, 65, np.inf],
    labels=['1 - Baixo (<35%)', '2 - Médio (35-65%)', '3 - Alto (>65%)']
)
res['Faixa_Risco_Desempenho'] = pd.cut(
    res['P_Desempenho_Risco_%'], bins=[-np.inf, 35, 65, np.inf],
    labels=['1 - Baixo (<35%)', '2 - Médio (35-65%)', '3 - Alto (>65%)']
)

res['Faixa_Distancia'] = df_unique['Qual a distância percorrida da sua casa até o campus?']
res['Ord_Distancia_Campus'] = X_eng['Ord_Distancia_Campus']
res['Ord_Dificuldade_Campus'] = X_eng['Ord_Dificuldade_Campus']
res['Ord_Base_Matematica'] = X_eng['Ord_Base_Matematica']
res['Ord_Facilidade_Aulas'] = X_eng['Ord_Facilidade_Aulas']
res['Ord_Vinculos_Sociais'] = X_eng['Ord_Vinculos_Sociais']
res['Qtd_Fatores_Permanencia'] = X_eng['Qtd_Fatores_Permanencia']
res['Qtd_Pressoes_Financeiras'] = X_eng['Qtd_Pressoes_Financeiras']
res['Qtd_Dificuldades_Trajeto'] = X_eng['Qtd_Dificuldades_Trajeto']
res['Fator_Trabalho'] = X_eng['Fator_Trabalho']
res['Fator_Financeiro'] = X_eng['Fator_Financeiro']
res['Fator_Saude'] = X_eng['Fator_Saude']
res['Fator_Distancia'] = X_eng['Fator_Distancia']

res = res.sort_values(by='Score_Vulnerabilidade', ascending=False).reset_index(drop=True)

df_longitudinal = (
    df_valid.groupby(['Semestre_Resposta', 'Qual o seu curso?'])
    .agg(
        Qtd_Respostas=('Matrícula (somente números)', 'count'),
        Taxa_Intencao_Evasao_Pct=('Você já considerou abandonar o curso?', lambda s: round((s != 'Não.').mean() * 100, 1)),
        Media_IRA_Individual=('IRA_Individual', lambda s: round(s.mean(), 2)),
        Media_IRA_Geral=('IRA_Geral', lambda s: round(s.mean(), 2)),
        Media_Frequencia_Pct=('Frequencia_Media', lambda s: round(s.mean(), 2)),
    )
    .reset_index()
    .rename(columns={'Qual o seu curso?': 'Curso'})
    .sort_values(by=['Semestre_Resposta', 'Curso'])
)

df_imp_all = pd.DataFrame({
    'Fator_Codificado': imp_ev.index,
    'Peso_Evasao_%': imp_ev.values.round(2)
})

with pd.ExcelWriter(ARQUIVO_SAIDA, engine='openpyxl') as writer:
    res.to_excel(writer, sheet_name='Predicao_Individual_131', index=False)
    df_imp_all.to_excel(writer, sheet_name='Pesos_Evasao_Refinado', index=False)
    df_longitudinal.to_excel(writer, sheet_name='Evolucao_Longitudinal_BI', index=False)

wb = openpyxl.load_workbook(ARQUIVO_SAIDA)
header_font = Font(bold=True, color="FFFFFF")
header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
crit_fill = PatternFill(start_color="F8D7DA", end_color="F8D7DA", fill_type="solid")
evas_fill = PatternFill(start_color="FFF3CD", end_color="FFF3CD", fill_type="solid")
ret_fill = PatternFill(start_color="D1ECF1", end_color="D1ECF1", fill_type="solid")
ok_fill = PatternFill(start_color="D4EDDA", end_color="D4EDDA", fill_type="solid")
border = Border(
    left=Side(style='thin', color='D9D9D9'), right=Side(style='thin', color='D9D9D9'),
    top=Side(style='thin', color='D9D9D9'), bottom=Side(style='thin', color='D9D9D9')
)

col_prioridade_idx = res.columns.get_loc('Nivel_Prioridade') + 1

for sname in wb.sheetnames:
    ws = wb[sname]
    ws.auto_filter.ref = ws.dimensions
    ws.freeze_panes = "A2"
    for cell in ws[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.border = border
            if sname == 'Predicao_Individual_131' and cell.column == col_prioridade_idx:
                val = str(cell.value)
                if 'Crítico' in val:
                    cell.fill = crit_fill
                elif 'Retenção' in val:
                    cell.fill = ret_fill
                elif 'Evasão' in val:
                    cell.fill = evas_fill
                elif 'Estável' in val:
                    cell.fill = ok_fill
    for col in ws.columns:
        max_len = max((len(str(c.value)) for c in col if c.value is not None), default=10)
        ws.column_dimensions[col[0].column_letter].width = min(max_len + 3, 45)

wb.save(ARQUIVO_SAIDA)
print(f"\n✅ Concluído! Planilha BI gerada com sucesso: {ARQUIVO_SAIDA}")
print("\nResumo de Prioridades (Evasão vs Retenção):")
print(res['Nivel_Prioridade'].value_counts())
print("\nTop 5 Preditores (Gini %):")
print(imp_ev.head(5).round(2))