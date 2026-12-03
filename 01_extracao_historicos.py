import os
import re
import unicodedata
import warnings
import pandas as pd
import pdfplumber

warnings.filterwarnings("ignore")

def normalizar(texto):
    if not isinstance(texto, str):
        return ""
    texto = texto.lower()
    return ''.join(c for c in unicodedata.normalize('NFD', texto) if unicodedata.category(c) != 'Mn')

eixos_por_curso = {
    'ADS': {
        'Formacao_Basica_Ciencia_Computacao': ['introducao a computacao', 'introducao a seguranca da informacao', 'governanca de tic'],
        'Formacao_Tecnologica_Engenharia_Software': ['laboratorio de programacao', 'fundamentos de programacao', 'engenharia de software', 'programacao orientada a objetos', 'design de interfaces', 'programacao web', 'jogos digitais', 'sistemas embarcados', 'gestao de projetos', 'aplicativos moveis'],
        'Formacao_Tecnologica_SO_e_Redes': ['sistemas operacionais', 'redes de computadores', 'analise e projeto de sistemas', 'sistemas distribuidos'],
        'Formacao_Banco_de_Dados': ['estrutura de dados', 'fundamentos de banco de dados'],
        'Formacao_Complementar_e_Humanistica': ['etica e legislacao', 'empreendedorismo e inovacao'],
        'Formacao_Suplementar': ['metodologia da pesquisa', 'projeto integrador']
    },
    'SI': {
        'Formacao_Basica_Matematica': ['matematica computacional', 'probabilidade e estatistica'],
        'Formacao_Basica_SO_e_Redes': ['arquitetura de computadores', 'redes de computadores', 'sistemas operacionais', 'administracao de sistemas'],
        'Formacao_Seguranca_Informacao': ['principios de seguranca', 'estrutura de dados', 'gestao de riscos', 'criptografia', 'seguranca em sistemas', 'inteligencia artificial', 'pericia forense', 'respostas a sinistros', 'governanca'],
        'Formacao_Basica_Programacao': ['laboratorio de programacao', 'fundamentos de programacao', 'desenvolvimento de sistemas'],
        'Formacao_Complementar_e_Humanistica': ['empreendedorismo e inovacao', 'etica e legislacao', 'afro-brasileira', 'responsabilidade socioambiental'],
        'Formacao_Suplementar': ['metodologia da pesquisa', 'projeto integrador', 'trabalho de conclusao']
    },
    'CD': {
        'Formacao_Matematica_Aplicada': ['matematica discreta', 'funcao em uma variavel', 'funcao em varias variaveis', 'algebra linear', 'geometria analitica', 'otimizacao continua', 'metodos numericos', 'equacoes diferenciais'],
        'Formacao_Estatistica': ['introducao a ciencia de dados', 'probabilidade e estatistica', 'inferencia estatistica', 'analise de regressao', 'laboratorio de ciencia de dados', 'visualizacao e exploracao', 'simulacao estocastica', 'metodos estatisticos', 'series temporais'],
        'Formacao_Basica_Programacao': ['fundamentos de programacao', 'orientada a objetos', 'estrutura de dados', 'complexidade e analise'],
        'Formacao_Banco_de_Dados': ['banco de dados', 'sistemas distribuidos', 'alto desempenho', 'computacao escalavel', 'sistemas embarcados'],
        'Formacao_Inteligencia_Computacional': ['inteligencia artificial', 'redes neurais', 'mineracao de dados', 'aprendizado de maquina', 'reconhecimento de padroes', 'aprendizado profundo', 'computacao evolutiva', 'linguagem natural'],
        'Comunicacao_Formacao_Humanistica_e_Gestao': ['empreendedorismo e inovacao', 'governanca', 'etica e legislacao', 'libras', 'afro-brasileira', 'responsabilidade socioambiental'],
        'Formacao_Suplementar': ['metodologia da pesquisa', 'projeto integrador', 'principio de seguranca', 'internet das coisas']
    },
    'Teatro': {
        'Praticas_Teoricas': ['linguagem teatral', 'estudos de dramaturgia', 'poeticas da cena', 'pesquisa, etica e politica', 'historia do teatro', 'trabalho de conclusao'],
        'Praticas_Pedagogicas': ['arte na educacao', 'corpo e educacao', 'voz e educacao', 'fundamentos filosoficos', 'observacao do ambiente', 'subjetividade e do comportamento', 'libras', 'didatica e praxis', 'observacao de praticas docentes', 'historia, legislacao', 'relacoes etnico-raciais', 'pratica docente', 'direitos humanos', 'tecnologias digitais', 'educacao inclusiva', 'material didatico'],
        'Praticas_Cenicas': ['improvisacao', 'apreciacao cenica', 'introducao a atuacao', 'estudos visuais', 'laboratorio de atuacao', 'introducao a direcao', 'processo de criacao', 'laboratorio de direcao', 'autorias coletivas', 'praticas de convivio', 'work in process']
    }
}

def gerar_mapa_disciplinas(sigla_curso):
    mapa = {}
    if sigla_curso in eixos_por_curso:
        for eixo, disciplinas in eixos_por_curso[sigla_curso].items():
            for d in disciplinas:
                mapa[normalizar(d)] = eixo
    return mapa

arquivo_planilha = 'Projeto_PAIP_2026_(respostas).xlsx'
pasta_base_historicos = 'historicos'

cursos_mapeamento = {
    'Análise e Desenvolvimento de Sistemas': 'ADS',
    'Ciência de Dados': 'CD',
    'Segurança da Informação': 'SI',
    'Teatro': 'Teatro'
}

def extrair_dados_do_pdf(caminho_pdf, mapa_disciplinas, eixos_curso):
    ano_ingresso = None
    ira_individual = None
    ira_geral = None
    horas_comp, horas_ext = 0, 0
    frequencias_brutas = {}
    notas_brutas = {}
    notas_por_grupo = {eixo: [] for eixo in eixos_curso.keys()}

    try:
        with pdfplumber.open(caminho_pdf) as pdf:
            texto_completo = ""
            linhas_totais = []
            for pagina in pdf.pages:
                txt = pagina.extract_text() or ""
                texto_completo += txt + "\n"
                linhas_totais.extend(txt.split("\n"))

        match_ano = re.search(r'Ano/Per[ií]odo Inicial:\s*(\d{4}\.\d)', texto_completo, re.IGNORECASE)
        if match_ano:
            ano_ingresso = match_ano.group(1)

        match_ira_ind = re.search(r'IRA\s*-\s*Individual[^\d\n]*(\d+[.,]\d+)', texto_completo, re.IGNORECASE)
        if match_ira_ind:
            ira_individual = float(match_ira_ind.group(1).replace(',', '.'))

        match_ira_ger = re.search(r'IRA\s*-\s*Geral[^\d\n]*(\d+[.,]\d+)', texto_completo, re.IGNORECASE)
        if match_ira_ger:
            ira_geral = float(match_ira_ger.group(1).replace(',', '.'))

        match_comp = re.search(r'Atividades Complementares\s*(?:\|\s*)?\d+\s*(?:\|\s*)?(\d+)', texto_completo)
        if match_comp:
            horas_comp = int(match_comp.group(1))

        match_ext = re.search(r'Extensão\s*(?:\|\s*)?\d+\s*(?:\|\s*)?(\d+)', texto_completo)
        if match_ext:
            horas_ext = int(match_ext.group(1))

        semestre_atual = None
        nome_disciplina_buffer = ""

        for linha in linhas_totais:
            linha_limpa = linha.strip()

            match_semestre = re.match(r'^(20\d{2}\.[12])$', linha_limpa)
            if match_semestre:
                semestre_atual = match_semestre.group(1)
                continue

            match_status = re.search(r'(\d{1,3}(?:\.\d{1,2})?)\s+(\d{1,2}(?:\.\d{1,2})?)\s+(?:APROVADO|REPROVADO)', linha_limpa, re.IGNORECASE)

            if match_status:
                freq = float(match_status.group(1))
                nota = float(match_status.group(2))

                if semestre_atual and freq <= 100:
                    if semestre_atual not in frequencias_brutas:
                        frequencias_brutas[semestre_atual] = []
                        notas_brutas[semestre_atual] = []
                    frequencias_brutas[semestre_atual].append(freq)
                    notas_brutas[semestre_atual].append(nota)

                texto_analise = normalizar(nome_disciplina_buffer + " " + linha_limpa)
                for chave_disc, eixo in mapa_disciplinas.items():
                    if chave_disc in texto_analise:
                        notas_por_grupo[eixo].append(nota)
                        break

                nome_disciplina_buffer = ""
            else:
                if not re.search(r'Docente|Página|Matrícula|Status|Componentes', linha_limpa, re.IGNORECASE):
                    nome_disciplina_buffer += " " + linha_limpa

    except Exception as e:
        print(f"Aviso: erro ao ler '{caminho_pdf}': {e}")

    medias = {}
    semestres_ordenados = sorted(frequencias_brutas.keys())

    for idx, sem in enumerate(semestres_ordenados, start=1):
        if frequencias_brutas[sem]:
            medias[f'Frequencia_Semestre_{idx}'] = round(sum(frequencias_brutas[sem]) / len(frequencias_brutas[sem]), 2)
        if notas_brutas[sem]:
            medias[f'IRA_Semestre_{idx}'] = round(sum(notas_brutas[sem]) / len(notas_brutas[sem]), 2)

    for eixo in eixos_curso.keys():
        notas = notas_por_grupo[eixo]
        medias[eixo] = round(sum(notas) / len(notas), 2) if notas else None

    return ano_ingresso, ira_individual, ira_geral, horas_comp, horas_ext, medias

print("Carregando planilha principal...")
df_original = pd.read_excel(arquivo_planilha, engine='openpyxl')

col_data = 'Carimbo de data/hora'
if col_data not in df_original.columns:
    col_data = df_original.columns[0]

df_original['Data_Auxiliar'] = pd.to_datetime(df_original[col_data], dayfirst=True, errors='coerce')

def definir_semestre(data):
    if pd.isna(data):
        return ''
    ano = data.year
    mes = data.month

    if ano == 2025:
        return '2025.2'
    elif ano == 2026:
        if mes in [5, 6]:
            return '2026.1'
        elif mes in [9, 10]:
            return '2026.2'
        return f"2026.{1 if mes < 7 else 2}"
    return f"{ano}.{1 if mes < 7 else 2}"

df_original.insert(1, 'Semestre_Resposta', df_original['Data_Auxiliar'].apply(definir_semestre))
df_original.drop(columns=['Data_Auxiliar'], inplace=True)
print("Coluna 'Semestre_Resposta' gerada e inserida na base de dados.")

col_mat = 'Matrícula (somente números)'
col_curso = 'Qual o seu curso?'

df_original[col_mat] = df_original[col_mat].astype(str).str.strip().str.replace(r'\.0$', '', regex=True)
df_original[col_curso] = df_original[col_curso].astype(str).str.strip()

nome_saida_abas = 'Projeto_PAIP_2026_Planilha_1_(Paginas).xlsx'
nome_saida_unificada = 'Projeto_PAIP_2026_Planilha_2_(Unificada).xlsx'

lista_dfs_processados = []

print("Iniciando processamento por curso...")
with pd.ExcelWriter(nome_saida_abas, engine='openpyxl') as writer:
    for nome_longo, sigla in cursos_mapeamento.items():
        print(f"\n--- Processando aba do curso: {sigla} ---")

        df_curso = df_original[df_original[col_curso].str.contains(nome_longo, case=False, na=False)].copy()

        if df_curso.empty:
            print(f"Nenhum aluno encontrado para {sigla}. Pulando.")
            continue

        mapa_disciplinas_curso = gerar_mapa_disciplinas(sigla)
        eixos_deste_curso = eixos_por_curso[sigla]

        lista_anos, lista_iras_ind, lista_iras_ger, lista_comp, lista_ext = [], [], [], [], []
        dic_medias = {}

        for index, linha in df_curso.iterrows():
            mat = linha[col_mat]
            caminho = os.path.join(pasta_base_historicos, sigla, f"historico_{mat}.pdf")

            if os.path.exists(caminho):
                ano, ira_ind, ira_ger, hc, he, medias_calculadas = extrair_dados_do_pdf(caminho, mapa_disciplinas_curso, eixos_deste_curso)
                lista_anos.append(ano)
                lista_iras_ind.append(ira_ind)
                lista_iras_ger.append(ira_ger)
                lista_comp.append(hc)
                lista_ext.append(he)
                dic_medias[index] = medias_calculadas
            else:
                lista_anos.append(None)
                lista_iras_ind.append(None)
                lista_iras_ger.append(None)
                lista_comp.append(0)
                lista_ext.append(0)
                dic_medias[index] = {g: None for g in eixos_deste_curso.keys()}

        df_curso['Ano_Ingresso'] = lista_anos
        df_curso['IRA_Individual'] = lista_iras_ind
        df_curso['IRA_Geral'] = lista_iras_ger
        df_curso['Horas_Complementares'] = lista_comp
        df_curso['Horas_Extensao'] = lista_ext

        df_dinamico = pd.DataFrame.from_dict(dic_medias, orient='index')
        df_curso = pd.concat([df_curso, df_dinamico], axis=1)

        lista_dfs_processados.append(df_curso)

        df_curso.fillna('').to_excel(writer, sheet_name=sigla, index=False)
        print(f"Aba '{sigla}' gerada com {len(df_curso)} alunos.")

print("\nConsolidando versão unificada para o sistema de BI...")
df_unificado = pd.concat(lista_dfs_processados, ignore_index=True)
df_unificado['IRA_Individual'] = pd.to_numeric(df_unificado['IRA_Individual'], errors='coerce')
df_unificado = df_unificado.sort_values(
    by=[col_curso, 'IRA_Individual'],
    ascending=[True, False],
    na_position='last'
)
df_unificado = df_unificado.fillna('')
df_unificado.to_excel(nome_saida_unificada, index=False, engine='openpyxl')

print("\n✅ DUPLO SUCESSO!")
print(f"1. Planilha 1 (Múltiplas páginas) exportada como: '{nome_saida_abas}'")
print(f"2. Planilha 2 (Base Unificada e ordenada) exportada como: '{nome_saida_unificada}'")