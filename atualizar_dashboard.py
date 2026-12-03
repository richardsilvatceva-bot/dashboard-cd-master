import pandas as pd
import json
import os
import urllib.request
import urllib.error
import base64

# ==========================================
# CONFIGURAÇÕES PRINCIPAIS
# ==========================================
GITHUB_TOKEN = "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"
GITHUB_REPO = "richardsilvatceva-bot/dashboard-cd-master"
CAMINHO_PLANILHA = "Matris.xlsx"

# ==========================================
# FUNÇÕES AUXILIARES E TRATAMENTO
# ==========================================
MESES_MAP = {
    'JANEIRO': 1, 'FEVEREIRO': 2, 'MARÇO': 3, 'MARCO': 3,
    'ABRIL': 4, 'MAIO': 5, 'JUNHO': 6, 'JULHO': 7,
    'AGOSTO': 8, 'SETEMBRO': 9, 'OUTUBRO': 10,
    'NOVEMBRO': 11, 'DEZEMBRO': 12
}

def get_col_letter(col_idx):
    result = ""
    col_idx += 1
    while col_idx > 0:
        col_idx, remainder = divmod(col_idx - 1, 26)
        result = chr(65 + remainder) + result
    return result

def mapear_erros(xls):
    erros = []
    error_strings = ['#N/D', '#VALOR!', '#REF!', '#DIV/0!', '#NÚM!', '#NOME?', '#NULO!', '#N/A', '#VALUE!', '#NUM!', '#NULL!']
    for sheet_name in xls.sheet_names:
        df = pd.read_excel(xls, sheet_name)
        for row_idx, row in df.iterrows():
            for col_idx, value in enumerate(row):
                if str(value).strip().upper() in error_strings:
                    erros.append({"aba": sheet_name, "celula": f"{get_col_letter(col_idx)}{row_idx + 2}", "erro": str(value).strip().upper()})
    return erros

def formatar_data_mes_dia(mes, dia, ano=2026):
    if pd.isnull(mes) or pd.isnull(dia): return None
    mes_up = str(mes).strip().upper()
    dia_str = str(dia).strip().lower()
    if mes_up not in MESES_MAP or dia_str in ['', '(vazio)', 'nan', 'none']: return None
    try:
        return f"{ano}-{MESES_MAP[mes_up]:02d}-{int(float(dia)):02d}"
    except:
        return None

def tratar_valor_monetario(val):
    if pd.isnull(val) or val == '(vazio)': return 0.0
    if isinstance(val, (int, float)): return float(val)
    val_str = str(val).replace('R$', '').replace('\xa0', '').strip()
    if val_str in ['', '-']: return 0.0
    if ',' in val_str and '.' in val_str:
        val_str = val_str.replace('.', '').replace(',', '.') if val_str.rfind(',') > val_str.rfind('.') else val_str.replace(',', '')
    elif ',' in val_str: val_str = val_str.replace(',', '.')
    try: return float(val_str)
    except: return 0.0

# ==========================================
# FUNÇÃO PRINCIPAL DE LEITURA
# ==========================================
def gerar_json():
    arquivo_excel = CAMINHO_PLANILHA

    if not os.path.exists(arquivo_excel):
        print(f"Erro: Arquivo '{arquivo_excel}' não encontrado na pasta atual.")
        return

    print("A analisar dados da planilha local...")
    xls = pd.ExcelFile(arquivo_excel)
    erros_encontrados = mapear_erros(xls)

    # ==========================================
    # 1. CÍCLICO (TODAS AS 4 TABELAS DINÂMICAS)
    # ==========================================
    ciclico_dados, offenders, tratativas = [], [], []
    ciclico_locations_daily, ciclico_retrabalho_daily = [], []
    df_cic = pd.DataFrame()

    if 'Cíclico' in xls.sheet_names:
        df_cic_raw = pd.read_excel(xls, 'Cíclico', header=None)

        # 1A. Tabela Principal (Colunas A-J)
        if df_cic_raw.shape[1] >= 10:
            df_cic = df_cic_raw.iloc[1:, 0:10].copy()
            df_cic.columns = [str(c).strip() for c in df_cic_raw.iloc[0, 0:10].values]
            df_cic['DATA_STR'] = [formatar_data_mes_dia(m, d, 2026) for m, d in zip(df_cic['MÊS'], df_cic['DIA'])]

            for col in ['Soma de SISTEMA FINAL', 'Soma de FISICO FINAL', 'Soma de VALOR CONTAGEM', 'Soma de VALOR DO AJUSTE', 'Soma de AJUSTE']:
                if col in df_cic.columns:
                    df_cic[col] = df_cic[col].apply(tratar_valor_monetario)

            df_cic_valid = df_cic.dropna(subset=['DATA_STR']).copy()
            for data, group in df_cic_valid.groupby('DATA_STR'):
                aj_pos = float(group[group['Soma de VALOR DO AJUSTE'] > 0]['Soma de VALOR DO AJUSTE'].sum())
                aj_neg = float(group[group['Soma de VALOR DO AJUSTE'] < 0]['Soma de VALOR DO AJUSTE'].sum())
                ciclico_dados.append({
                    "data": data,
                    "valorContagem": float(group['Soma de VALOR CONTAGEM'].sum()),
                    "itensUnicos": int(group['ITEM 1° CONTAGEM'].nunique()),
                    "sistemaFinal": float(group['Soma de SISTEMA FINAL'].sum()),
                    "fisicoFinal": float(group['Soma de FISICO FINAL'].sum()),
                    "pecasDivergentes": float(group['Soma de AJUSTE'].abs().sum()),
                    "ajustePos": aj_pos,
                    "ajusteNeg": aj_neg,
                    "ajusteNet": float(group['Soma de VALOR DO AJUSTE'].sum())
                })

            of_group = df_cic_valid.groupby('ITEM 1° CONTAGEM').agg({'Soma de VALOR DO AJUSTE': 'sum'}).reset_index()
            top_of = of_group.assign(abs=of_group['Soma de VALOR DO AJUSTE'].abs()).sort_values('abs', ascending=False).head(50)
            for _, row in top_of.iterrows():
                sku_str = str(row['ITEM 1° CONTAGEM']).strip()
                if sku_str.endswith('.0'): sku_str = sku_str[:-2]
                offenders.append({"sku": sku_str, "valorAjuste": float(row['Soma de VALOR DO AJUSTE'])})

        # 1B. Tratativas / Pareto (Colunas M-P)
        if df_cic_raw.shape[1] >= 16:
            try:
                for _, row in df_cic_raw.iloc[3:, 12:16].dropna(subset=[13]).iterrows():
                    causa = str(row.iloc[1]).strip()
                    if causa.upper() in ['CAUSA', 'NAN', 'NONE', ''] or pd.isna(row.iloc[2]): continue
                    try:
                        tratativas.append({
                            "mes": str(row.iloc[0]).strip().upper(),
                            "causa": causa,
                            "qtd": int(float(row.iloc[2]))
                        })
                    except:
                        pass
            except:
                pass

        # 1C. Posições / Locações (Colunas S-X)
        if df_cic_raw.shape[1] >= 24:
            df_loc = df_cic_raw.iloc[1:, 18:24].copy()
            df_loc.columns = [str(c).strip() for c in df_cic_raw.iloc[0, 18:24].values]
            df_loc['DATA_STR'] = [formatar_data_mes_dia(m, d, 2026) for m, d in zip(df_loc['MÊS'], df_loc['DIA'])]
            df_loc['LOC_CLEAN'] = df_loc['LOCATION'].astype(str).str.strip().str.upper()
            df_loc = df_loc.dropna(subset=['DATA_STR'])
            df_loc = df_loc[~df_loc['LOC_CLEAN'].isin(['', 'NAN', 'NONE', '(VAZIO)', 'TOTAL GERAL'])]
            df_loc['AJUSTE_NUM'] = df_loc['Soma de AJUSTE'].apply(tratar_valor_monetario)
            df_loc['TIPO'] = df_loc['LOC_CLEAN'].str[:2].apply(lambda x: 'PD+PR' if x in ['PD', 'PR'] else x)

            for data, group in df_loc.groupby('DATA_STR'):
                total_loc = int(len(group))
                sem_erro = int((group['AJUSTE_NUM'] == 0).sum())
                erros = int((group['AJUSTE_NUM'] != 0).sum())
                tipos_dict = {}
                for tipo, tg in group.groupby('TIPO'):
                    tipos_dict[tipo] = {
                        "total": int(len(tg)),
                        "semErro": int((tg['AJUSTE_NUM'] == 0).sum())
                    }
                ciclico_locations_daily.append({
                    "data": data,
                    "total": total_loc,
                    "semErro": sem_erro,
                    "erros": erros,
                    "tipos": tipos_dict
                })

        # 1D. Retrabalho: 2ª e 3ª Contagem (Colunas AA-AE)
        if df_cic_raw.shape[1] >= 31:
            df_ret = df_cic_raw.iloc[1:, 26:31].copy()
            df_ret['DATA_STR'] = [formatar_data_mes_dia(m, d, 2026) for m, d in zip(df_ret.iloc[:, 0], df_ret.iloc[:, 1])]
            df_ret = df_ret.dropna(subset=['DATA_STR']).copy()
            df_ret['C2'] = df_ret.iloc[:, 3].apply(tratar_valor_monetario).astype(int)
            df_ret['C3'] = df_ret.iloc[:, 4].apply(tratar_valor_monetario).astype(int)

            for data, group in df_ret.groupby('DATA_STR'):
                ciclico_retrabalho_daily.append({
                    "data": data,
                    "cont2": int(group['C2'].sum()),
                    "cont3": int(group['C3'].sum())
                })

    # 2. NET
    df_net = pd.read_excel(xls, 'NET') if 'NET' in xls.sheet_names else pd.DataFrame()
    net_dados = []
    net_ytd = {"netVal": 0.0, "netPct": 0.0}
    if not df_net.empty:
        ytd_col_idx = None
        for col_idx in range(len(df_net.columns)):
            for row_idx in range(min(5, len(df_net))):
                if 'YTD' in str(df_net.iloc[row_idx, col_idx]).upper():
                    ytd_col_idx = col_idx; break
            if ytd_col_idx is not None: break

        if ytd_col_idx is not None:
            for r in range(len(df_net)):
                val_col1 = str(df_net.iloc[r, 1]).strip().upper()
                if val_col1 == 'NET': net_ytd["netVal"] = tratar_valor_monetario(df_net.iloc[r, ytd_col_idx])
                elif val_col1 == '% NET': net_ytd["netPct"] = tratar_valor_monetario(df_net.iloc[r, ytd_col_idx])

        meses = ['JANEIRO', 'FEVEREIRO', 'MARÇO', 'ABRIL', 'MAIO', 'JUNHO', 'JULHO', 'AGOSTO', 'SETEMBRO', 'OUTUBRO', 'NOVEMBRO', 'DEZEMBRO']
        idx = df_net.set_index(df_net.columns[1])
        def ex(ch, m_id):
            try: return tratar_valor_monetario(idx.loc[ch].iloc[m_id])
            except: return 0.0
        for i, mes in enumerate(meses):
            net_dados.append({"mes": mes, "divcic": ex('DIVCIC', i+1), "ajusteNeg": ex('Ajuste Cíclico Negativo', i+1), "ajustePos": ex('Ajuste Cíclico Positivo', i+1), "sobras": ex('Sobras Processadas', i+1), "avaria": ex('Avaria Processo', i+1), "netVal": ex('NET', i+1), "netPct": ex('% NET', i+1), "grossVal": ex('GROSS', i+1), "grossPct": ex('% GROSS', i+1)})

    # 3. PLANEJAMENTO
    df_plan = pd.read_excel(xls, 'Planejamento') if 'Planejamento' in xls.sheet_names else pd.DataFrame()
    plan_dados, plan_curvas = [], {}
    plan_skus = {}
    if not df_plan.empty:
        df_plan['DATA_STR'] = pd.to_datetime(df_plan['DATA'], dayfirst=True, errors='coerce').dt.strftime('%Y-%m-%d')
        df_plan['Curva ABC'] = df_plan['Curva ABC'].fillna('Sem Curva')
        for data, group in df_plan.dropna(subset=['DATA_STR']).groupby(['DATA_STR', 'Curva ABC']).size().reset_index(name='qtd').groupby('DATA_STR'):
            plan_dados.append({"data": data, "total": int(group['qtd'].sum()), "curvas": {r['Curva ABC']: int(r['qtd']) for _, r in group.iterrows()}})
        if 'OBSERVAÇÃO' in df_plan.columns:
            for c in df_plan['Curva ABC'].unique():
                df_c = df_plan[df_plan['Curva ABC'] == c]
                obs = df_c['OBSERVAÇÃO'].astype(str).str.upper()
                plan_curvas[str(c)] = {"contado": int(len(df_c[obs == 'PLANEJADO'])), "pendente": int(len(df_c[obs == 'PENDENTE']))}

        df_plan_cols = [str(c).strip().upper() for c in df_plan.columns]
        c_item_plan = next((orig for orig, up in zip(df_plan.columns, df_plan_cols) if 'ITEM' in up or 'MATERIAL' in up or 'PRODUTO' in up or 'SKU' in up), None)
        if c_item_plan:
            for _, row in df_plan.dropna(subset=['DATA_STR']).iterrows():
                d = row['DATA_STR']
                sku = str(row[c_item_plan]).strip()
                if sku.endswith('.0'): sku = sku[:-2]
                if sku and sku.lower() not in ['nan', 'none', '(vazio)', 'total']:
                    if d not in plan_skus: plan_skus[d] = set()
                    plan_skus[d].add(sku)

    cont_skus = {}
    if not df_cic.empty and 'DATA_STR' in df_cic.columns:
        df_cic_cols = [str(c).upper() for c in df_cic.columns]
        c_item_cic = next((orig for orig, up in zip(df_cic.columns, df_cic_cols) if 'ITEM' in up and ('CONT' in up or '1' in up)), None)
        if not c_item_cic: c_item_cic = next((orig for orig, up in zip(df_cic.columns, df_cic_cols) if 'ITEM' in up or 'SKU' in up or 'MATERIAL' in up), None)
        if c_item_cic:
            for _, row in df_cic.dropna(subset=['DATA_STR']).iterrows():
                d = row['DATA_STR']
                sku = str(row[c_item_cic]).strip()
                if sku.endswith('.0'): sku = sku[:-2]
                if sku and sku.lower() not in ['nan', 'none', '(vazio)', 'total']:
                    if d not in cont_skus: cont_skus[d] = set()
                    cont_skus[d].add(sku)

    aba_cont = next((s for s in xls.sheet_names if ('contagen' in s.lower() or 'contagem' in s.lower()) and 'ciclico' not in s.lower()), None)
    if aba_cont:
        df_cont = pd.read_excel(xls, aba_cont)
        c_data_cont = next((c for c in df_cont.columns if 'DATA' in str(c).upper()), None)
        c_item_cont = next((c for c in df_cont.columns if 'ITEM' in str(c).upper() or 'MATERIAL' in str(c).upper() or 'SKU' in str(c).upper()), None)
        if c_data_cont and c_item_cont:
            df_cont['DATA_STR'] = pd.to_datetime(df_cont[c_data_cont], dayfirst=True, errors='coerce').dt.strftime('%Y-%m-%d')
            for _, row in df_cont.dropna(subset=['DATA_STR']).iterrows():
                d = row['DATA_STR']
                sku = str(row[c_item_cont]).strip()
                if sku.endswith('.0'): sku = sku[:-2]
                if sku and sku.lower() not in ['nan', 'none', '(vazio)', 'total']:
                    if d not in cont_skus: cont_skus[d] = set()
                    cont_skus[d].add(sku)

    daily_comparativo, divergencias = [], []
    todas_datas = sorted(list(set(plan_skus.keys()).union(set(cont_skus.keys()))))
    for d in todas_datas:
        p_set, c_set = plan_skus.get(d, set()), cont_skus.get(d, set())
        daily_comparativo.append({"data": d, "planejado": len(p_set), "contado": len(c_set)})
        for sku in (p_set - c_set): divergencias.append({"data": d, "sku": sku, "motivo": "Planejado e não contado"})
        for sku in (c_set - p_set): divergencias.append({"data": d, "sku": sku, "motivo": "Contado e não planejado"})
    divergencias = sorted(divergencias, key=lambda x: x['data'], reverse=True)

    # 4. REPICKING
    df_rep = pd.read_excel(xls, 'Repicking') if 'Repicking' in xls.sheet_names else pd.DataFrame()
    rep_dados, rep_turnos = [], []
    if not df_rep.empty:
        df_rep['DATA_STR'] = pd.to_datetime(df_rep['DATA'], dayfirst=True, errors='coerce').dt.strftime('%Y-%m-%d')
        df_rep['TRAT_UP'] = df_rep['TRATATIVA'].astype(str).str.upper()
        df_rep['LANC_UP'] = df_rep['LANÇAMENTO'].astype(str).str.upper().str.strip()
        for data, group in df_rep.dropna(subset=['DATA_STR']).groupby('DATA_STR'):
            lanc_diario = {}
            for l in ['REPICKING', 'FALTA', 'CORTE']:
                df_l = group[group['LANC_UP'] == l]
                lanc_diario[l] = {"qtd": len(df_l), "valor": sum(tratar_valor_monetario(v) for v in df_l['VALOR'])}
            rep_dados.append({"data": data, "apontamentos": len(group), "encontrados": int(len(group[group['TRAT_UP'].str.contains('ENCONTRADO ANTES', na=False)])), "repickFeito": int(len(group[group['Status'].astype(str).str.contains('REPICKING', na=False)])), "valorRepicking": lanc_diario['REPICKING']['valor'], "lancamentos": lanc_diario})
        for _, row in df_rep.groupby('TURNO').agg(ocorrencias=('CHAVE', 'count'), itens=('Quantidade ', 'sum')).reset_index().iterrows():
            if str(row['TURNO']) not in ['0', 'nan']: rep_turnos.append({"turno": str(row['TURNO']), "ocorrencias": int(row['ocorrencias']), "itens": tratar_valor_monetario(row['itens'])})

    # 5. CORTES
    aba_cortes = next((s for s in xls.sheet_names if 'cortes' in s.lower()), None)
    df_cortes = pd.read_excel(xls, aba_cortes, header=None) if aba_cortes else pd.DataFrame()
    cortes_dados, cortes_itens = [], []
    if not df_cortes.empty:
        header_row = -1
        idx_d1 = idx_m1 = idx_i1 = idx_p1 = idx_v1 = idx_d2 = idx_i2 = idx_v2 = -1
        for r in range(min(15, len(df_cortes))):
            row_vals = [str(v).upper().strip() for v in df_cortes.iloc[r].values]
            if 'DATA' in row_vals and 'MOTIVO' in row_vals:
                header_row, idx_d1, idx_m1 = r, row_vals.index('DATA'), row_vals.index('MOTIVO')
                for i in range(idx_m1 + 1, len(row_vals)):
                    if 'ITEM' in row_vals[i] and idx_i1 == -1: idx_i1 = i
                    elif ('QTD' in row_vals[i] or 'PÇ' in row_vals[i] or 'PEÇA' in row_vals[i]) and idx_p1 == -1: idx_p1 = i
                    elif 'VALOR' in row_vals[i] and idx_v1 == -1: idx_v1 = i
                for i in range(idx_v1 + 1, len(row_vals)):
                    if 'DATA' in row_vals[i] and idx_d2 == -1: idx_d2 = i
                    elif 'ITEM' in row_vals[i] and idx_i2 == -1: idx_i2 = i
                    elif 'VALOR' in row_vals[i] and idx_v2 == -1: idx_v2 = i
                if idx_d2 == -1: idx_d2 = idx_d1
                break

        if header_row != -1:
            curr_d1 = curr_d2 = None
            for r in range(header_row + 1, len(df_cortes)):
                if idx_d1 != -1:
                    v1 = df_cortes.iloc[r, idx_d1]
                    if pd.notna(v1) and str(v1).strip().lower() not in ['', '(vazio)', 'nan']: curr_d1 = str(v1).strip()
                if curr_d1 and 'TOTAL' not in curr_d1.upper():
                    mot = str(df_cortes.iloc[r, idx_m1]).strip().upper() if idx_m1 != -1 else "OUTROS"
                    if mot not in ['NAN', 'NONE', ''] and pd.notna(df_cortes.iloc[r, idx_m1]):
                        dstr1 = pd.to_datetime(curr_d1, dayfirst=True, errors='coerce').strftime('%Y-%m-%d')
                        if dstr1 != 'NaT': cortes_dados.append({"data": dstr1, "motivo": mot, "itens": int(tratar_valor_monetario(df_cortes.iloc[r, idx_i1])) if idx_i1 != -1 else 0, "pecas": int(tratar_valor_monetario(df_cortes.iloc[r, idx_p1])) if idx_p1 != -1 else 0, "valor": tratar_valor_monetario(df_cortes.iloc[r, idx_v1]) if idx_v1 != -1 else 0})
                if idx_d2 != -1:
                    v2 = df_cortes.iloc[r, idx_d2]
                    if pd.notna(v2) and str(v2).strip().lower() not in ['', '(vazio)', 'nan']: curr_d2 = str(v2).strip()
                if curr_d2 and 'TOTAL' not in curr_d2.upper() and idx_i2 != -1:
                    item_sku = str(df_cortes.iloc[r, idx_i2]).strip()
                    if item_sku.lower() not in ['nan', 'none', '', '(vazio)'] and pd.notna(df_cortes.iloc[r, idx_i2]):
                        dstr2 = pd.to_datetime(curr_d2, dayfirst=True, errors='coerce').strftime('%Y-%m-%d')
                        if dstr2 != 'NaT': cortes_itens.append({"data": dstr2, "item": item_sku, "valor": tratar_valor_monetario(df_cortes.iloc[r, idx_v2]) if idx_v2 != -1 else 0})

    # 6. SOBRAS
    aba_sobras = next((s for s in xls.sheet_names if 'sobras' in s.lower()), None)
    df_sobras = pd.read_excel(xls, aba_sobras, header=None) if aba_sobras else pd.DataFrame()
    sobras_dados, sobras_detalhe, sku_map = [], [], {}
    if not df_sobras.empty:
        header_1 = -1
        idx_st1 = idx_prod1 = idx_mc1 = idx_loc1 = idx_val1 = -1
        for r in range(min(15, len(df_sobras))):
            row_vals = [str(v).upper().strip() for v in df_sobras.iloc[r].values[:6]]
            if 'STATUS' in row_vals and 'MARCA' in row_vals:
                header_1, idx_st1, idx_prod1, idx_mc1 = r, row_vals.index('STATUS') if 'STATUS' in row_vals else -1, row_vals.index('PRODUTO') if 'PRODUTO' in row_vals else -1, row_vals.index('MARCA') if 'MARCA' in row_vals else -1
                idx_loc1 = next((i for i, v in enumerate(row_vals) if 'LOCA' in v), -1)
                idx_val1 = next((i for i, v in enumerate(row_vals) if 'VALOR' in v and i >= idx_mc1), -1)
                break
        if header_1 != -1:
            curr_st, curr_mc = "INDEFINIDO", "SEM MARCA"
            for r in range(header_1 + 1, len(df_sobras)):
                if idx_st1 != -1:
                    val = str(df_sobras.iloc[r, idx_st1]).strip()
                    if val.lower() not in ['nan', 'none', '', '(vazio)']: curr_st = val.upper()
                if 'TOTAL' in curr_st: continue
                if idx_mc1 != -1:
                    val = str(df_sobras.iloc[r, idx_mc1]).strip()
                    if val.lower() not in ['nan', 'none', '', '(vazio)']: curr_mc = val.upper()
                prod = ""
                if idx_prod1 != -1:
                    prod = str(df_sobras.iloc[r, idx_prod1]).strip()
                    if prod.lower() in ['nan', 'none', '', '(vazio)'] or 'TOTAL' in prod.upper(): continue
                loc_val = tratar_valor_monetario(df_sobras.iloc[r, idx_loc1]) if idx_loc1 != -1 else 0
                val_val = tratar_valor_monetario(df_sobras.iloc[r, idx_val1]) if idx_val1 != -1 else 0
                if prod: sku_map[prod] = {"status": curr_st, "marca": curr_mc}
                if curr_st != 'RESGATADO': sobras_dados.append({"status": curr_st, "marca": curr_mc, "locacoes": int(loc_val), "valor": val_val})

        header_2 = -1
        idx_prod2 = idx_qtd2 = idx_val2 = -1
        for r in range(min(15, len(df_sobras))):
            row_vals = [str(v).upper().strip() for v in df_sobras.iloc[r].values]
            if any('QTD' in v for v in row_vals):
                header_2 = r
                for i, v in enumerate(row_vals):
                    if 'PRODUTO' in v and i >= 5: idx_prod2 = i
                    elif 'QTD' in v: idx_qtd2 = i
                    elif 'VALOR' in v and i > 4: idx_val2 = i
                break
        if header_2 != -1 and idx_prod2 != -1:
            for r in range(header_2 + 1, len(df_sobras)):
                prod = str(df_sobras.iloc[r, idx_prod2]).strip()
                if prod.lower() in ['nan', 'none', '', '(vazio)', 'total geral', 'total']: continue
                info = sku_map.get(prod, {"status": "INDEFINIDO", "marca": "SEM MARCA"})
                if info["status"] == 'RESGATADO': continue
                qtd = tratar_valor_monetario(df_sobras.iloc[r, idx_qtd2]) if idx_qtd2 != -1 else 0
                val = tratar_valor_monetario(df_sobras.iloc[r, idx_val2]) if idx_val2 != -1 else 0
                sobras_detalhe.append({"status": info["status"], "produto": prod, "qtd": int(qtd), "valor": val})

    # 7. PICLINHA E DIVCIC
    aba_pic = next((s for s in xls.sheet_names if ('piclinha' in s.lower() or 'divcic' in s.lower()) and 'net' not in s.lower()), None)
    df_pic_raw = pd.read_excel(xls, aba_pic, header=None) if aba_pic else pd.DataFrame()
    pic_dados, saldos_divcic, saldos_piclinha, todos_saldos = [], {}, {}, []
    if not df_pic_raw.empty:
        header_idx = -1
        for i, r in df_pic_raw.iterrows():
            if any('FAMILIA' in str(v).upper() or 'FAMÍLIA' in str(v).upper() for v in r.values):
                header_idx = i; break
        if header_idx != -1:
            df_pic_classico = df_pic_raw.iloc[header_idx+1:].reset_index(drop=True)
            df_pic_classico.columns = df_pic_raw.iloc[header_idx]
            fam_cols = [i for i, c in enumerate(df_pic_classico.columns) if 'FAMILIA' in str(c).upper() or 'FAMÍLIA' in str(c).upper()]
            for f_idx in fam_cols:
                setor = 'PICLINHA' if f_idx < 5 else 'DIVCIC'
                for _, row in df_pic_classico.iterrows():
                    try:
                        f, a, v = str(row.iloc[f_idx]).strip(), row.iloc[f_idx + 1], tratar_valor_monetario(row.iloc[f_idx + 3])
                        if f.lower() in ['nan', 'none', '(vazio)', 'total', ''] or pd.isna(a): continue
                        pic_dados.append({"setor": setor, "familia": f, "aging": int(float(a)), "valor": v})
                    except: pass

        header_row_saldos = -1
        idx_div = idx_pic = -1
        for r in range(min(15, len(df_pic_raw))):
            row_vals = [str(v).upper().strip() for v in df_pic_raw.iloc[r].values]
            if 'SALDO DIVCIC' in row_vals or 'SALDO PICLINHA' in row_vals:
                header_row_saldos, idx_div, idx_pic = r, row_vals.index('SALDO DIVCIC') if 'SALDO DIVCIC' in row_vals else -1, row_vals.index('SALDO PICLINHA') if 'SALDO PICLINHA' in row_vals else -1
                break
        if header_row_saldos != -1:
            if idx_div != -1:
                idx_div_val = idx_div + 2 if (idx_div + 2) < len(df_pic_raw.columns) else -1
                for i in range(header_row_saldos + 2, len(df_pic_raw)):
                    sku = str(df_pic_raw.iloc[i, idx_div]).strip()
                    if sku.lower() in ['nan', 'none', '', '(vazio)', 'total geral']: continue
                    if pd.isna(df_pic_raw.iloc[i, idx_div]): break
                    qtd = tratar_valor_monetario(df_pic_raw.iloc[i, idx_div+1])
                    val = tratar_valor_monetario(df_pic_raw.iloc[i, idx_div_val]) if idx_div_val != -1 else 0
                    saldos_divcic[sku] = {"qtd": int(qtd), "valor": val}
                    todos_saldos.append({"sku": sku, "setor": "DIVCIC", "qtd": int(qtd), "valor": val})
            if idx_pic != -1:
                idx_pic_val = idx_pic + 2 if (idx_pic + 2) < len(df_pic_raw.columns) else -1
                for i in range(header_row_saldos + 2, len(df_pic_raw)):
                    sku = str(df_pic_raw.iloc[i, idx_pic]).strip()
                    if sku.lower() in ['nan', 'none', '', '(vazio)', 'total geral']: continue
                    if pd.isna(df_pic_raw.iloc[i, idx_pic]): break
                    qtd = tratar_valor_monetario(df_pic_raw.iloc[i, idx_pic+1])
                    val = tratar_valor_monetario(df_pic_raw.iloc[i, idx_pic_val]) if idx_pic_val != -1 else 0
                    saldos_piclinha[sku] = {"qtd": int(qtd), "valor": val}
                    todos_saldos.append({"sku": sku, "setor": "PICLINHA", "qtd": int(qtd), "valor": val})

    cruzamento_sobras = []
    for item in sobras_detalhe:
        if item['status'] != 'PENDENTE': continue
        sku = item['produto']
        sd, sp = saldos_divcic.get(sku, {"qtd": 0, "valor": 0}), saldos_piclinha.get(sku, {"qtd": 0, "valor": 0})
        if sd["qtd"] > 0 or sp["qtd"] > 0:
            cruzamento_sobras.append({"status": item['status'], "sku": sku, "qtd_sobra": item['qtd'], "valor_sobra": item['valor'], "saldo_divcic": sd["qtd"], "saldo_piclinha": sp["qtd"], "valor_saldo": sd["valor"] + sp["valor"], "resgate_tipo": "TOTAL" if (sd["qtd"] + sp["qtd"]) >= item['qtd'] else "PARCIAL"})
    cruzamento_sobras = sorted(cruzamento_sobras, key=lambda x: x['valor_sobra'], reverse=True)
    sobras_qtd_map = {item['produto']: item['qtd'] for item in sobras_detalhe}
    for s in todos_saldos:
        sqtd = sobras_qtd_map.get(s['sku'], 0)
        s['tem_sobra'], s['qtd_sobra'] = "SIM" if sqtd > 0 else "NÃO", sqtd
    top20_saldos = sorted(todos_saldos, key=lambda x: x['valor'], reverse=True)[:20]

    # 8. AVARIAS
    aba_avarias = next((s for s in xls.sheet_names if 'avarias' in s.lower()), None)
    avarias_dados = []
    if aba_avarias:
        df_avarias = pd.read_excel(xls, aba_avarias)
        if not df_avarias.empty:
            df_avarias.columns = [str(c).strip() for c in df_avarias.columns]
            c_data = next((c for c in df_avarias.columns if 'data' in c.lower() or 'rótulos' in c.lower()), df_avarias.columns[0])
            c_mot = next((c for c in df_avarias.columns if 'motivo' in c.lower()), df_avarias.columns[1] if len(df_avarias.columns)>1 else None)
            c_oco = next((c for c in df_avarias.columns if 'ocorrência' in c.lower() or 'ocorrencia' in c.lower()), df_avarias.columns[2] if len(df_avarias.columns)>2 else None)
            c_val = next((c for c in df_avarias.columns if 'soma' in c.lower() or 'r$' in c.lower() or 'valor' in c.lower()), df_avarias.columns[3] if len(df_avarias.columns)>3 else None)

            if c_data in df_avarias.columns:
                df_avarias[c_data] = df_avarias[c_data].ffill()
                for _, row in df_avarias.iterrows():
                    dr, mot, oc = row.get(c_data), str(row.get(c_mot)).strip(), str(row.get(c_oco)).strip()
                    if pd.isna(dr) or 'total' in str(dr).lower() or '(vazio)' in str(dr).lower() or mot.lower() in ['nan', 'none', '']: continue
                    try:
                        dstr = pd.to_datetime(dr, dayfirst=True, errors='coerce').strftime('%Y-%m-%d')
                        if dstr != 'NaT': avarias_dados.append({"data": dstr, "motivo": mot.upper(), "ocorrencia": oc.upper() if oc.lower() not in ['nan','none',''] else 'OUTROS', "valor": tratar_valor_monetario(row.get(c_val))})
                    except: pass

    # 9. ACURACIDADE
    aba_acuracidade = next((s for s in xls.sheet_names if 'acuraci' in s.lower()), None)
    acuracidade_dados = {"net": [], "locacao": []}
    if aba_acuracidade:
        df_acu = pd.read_excel(xls, aba_acuracidade, header=None)
        col_net = col_loc = -1
        for r in range(min(10, len(df_acu))):
            for c in range(len(df_acu.columns)):
                val = str(df_acu.iloc[r, c]).strip().upper()
                if val == 'NET': col_net = c
                if 'LOCA' in val: col_loc = c
        def extrair_bloco(col_start):
            res = []
            if col_start == -1: return res
            row_start = -1
            c_mes, c_meta, c_res = col_start, col_start+1, col_start+2
            meses_str = ['JANEIRO', 'FEVEREIRO', 'MARÇO', 'ABRIL', 'MAIO', 'JUNHO', 'JULHO', 'AGOSTO', 'SETEMBRO', 'OUTUBRO', 'NOVEMBRO', 'DEZEMBRO']
            for r in range(min(15, len(df_acu))):
                row_vals = [str(df_acu.iloc[r, c]).strip().upper() for c in range(col_start, min(col_start+4, len(df_acu.columns)))]
                if any(m in v for m in meses_str for v in row_vals) or 'META' in row_vals:
                    row_start = r; break
            if row_start != -1:
                for r in range(max(0, row_start-2), min(row_start+2, len(df_acu))):
                    for c in range(col_start-1, min(col_start+4, len(df_acu.columns))):
                        if c < 0: continue
                        v = str(df_acu.iloc[r, c]).strip().upper()
                        if v in meses_str or 'MÊS' in v or 'MES' in v: c_mes = c
                        elif 'META' in v: c_meta = c
                        elif 'RESULTADO' in v: c_res = c
                for r in range(row_start, len(df_acu)):
                    mes_val = str(df_acu.iloc[r, c_mes]).strip().upper()
                    mes_nome = next((m for m in meses_str if m[:3] in mes_val), None)
                    if mes_nome:
                        meta_str, res_str = str(df_acu.iloc[r, c_meta]).strip().upper(), str(df_acu.iloc[r, c_res]).strip().upper()
                        meta_val = tratar_valor_monetario(meta_str) if meta_str not in ['NAN', 'NONE', '', '(VAZIO)'] else None
                        res_val = tratar_valor_monetario(res_str) if res_str not in ['NAN', 'NONE', '', '(VAZIO)'] else None
                        if meta_val is not None: res.append({"mes": mes_nome, "meta": meta_val, "resultado": res_val})
            return res
        acuracidade_dados['net'] = extrair_bloco(max(0, col_net if col_net != -1 else 0))
        acuracidade_dados['locacao'] = extrair_bloco(col_loc if col_loc != -1 else 4)

    # 10. ESTOQUE DIÁRIO
    aba_estoque = next((s for s in xls.sheet_names if 'estoque' in s.lower() and 'di' in s.lower()), None)
    estoque_diario_dados = []
    if aba_estoque:
        df_est = pd.read_excel(xls, aba_estoque)
        if not df_est.empty:
            df_est.columns = [str(c).strip() for c in df_est.columns]
            c_data = next((c for c in df_est.columns if 'data' in c.lower()), None)
            c_val = next((c for c in df_est.columns if 'valor' in c.lower() or 'r$' in c.lower()), None)

            if c_data and c_val:
                df_est[c_data] = pd.to_datetime(df_est[c_data], dayfirst=True, errors='coerce')
                for _, row in df_est.dropna(subset=[c_data]).iterrows():
                    dstr = row[c_data].strftime('%Y-%m-%d')
                    val = tratar_valor_monetario(row[c_val])
                    estoque_diario_dados.append({"data": dstr, "valor": val})

    json_final = {
        "erros": erros_encontrados,
        "ciclico": {
            "daily": ciclico_dados,
            "locations_daily": ciclico_locations_daily,
            "retrabalho_daily": ciclico_retrabalho_daily,
            "offenders": offenders,
            "tratativas": tratativas
        },
        "net": net_dados, "net_ytd": net_ytd,
        "planejamento": {"daily": plan_dados, "curvas": plan_curvas, "comparativo": daily_comparativo, "divergencias": divergencias},
        "repicking": {"daily": rep_dados, "turnos": rep_turnos},
        "cortes": {"daily": cortes_dados, "itens": cortes_itens},
        "sobras": sobras_dados,
        "sobras_cruzamento": cruzamento_sobras,
        "pic_div": pic_dados,
        "top_saldos": top20_saldos,
        "avarias": avarias_dados,
        "acuracidade": acuracidade_dados,
        "estoque_diario": estoque_diario_dados
    }

    with open('dados.json', 'w', encoding='utf-8') as f:
        json.dump(json_final, f, ensure_ascii=False, indent=4)

    print("✓ Ficheiro 'dados.json' gerado localmente com os novos dados do Cíclico!")

    try:
        print(f"\nA enviar o novo 'dados.json' para o GitHub ({GITHUB_REPO})...")
        with open('dados.json', 'r', encoding='utf-8') as f:
            conteudo = f.read()

        url = f"https://api.github.com/repos/{GITHUB_REPO}/contents/dados.json"
        headers = {
            "Authorization": f"token {GITHUB_TOKEN}",
            "Accept": "application/vnd.github.v3+json",
            "User-Agent": "Python-Upload-Script"
        }

        sha = None
        try:
            req_get = urllib.request.Request(url, headers=headers)
            with urllib.request.urlopen(req_get) as response:
                sha = json.loads(response.read().decode())['sha']
        except urllib.error.HTTPError as e:
            if e.code != 404: raise e

        payload = {
            "message": "Atualização Cíclico (Acuracidade, Tipos de Locação e Retrabalho) 🚀",
            "content": base64.b64encode(conteudo.encode('utf-8')).decode('utf-8')
        }
        if sha: payload["sha"] = sha

        req_put = urllib.request.Request(url, data=json.dumps(payload).encode('utf-8'), headers=headers, method="PUT")
        with urllib.request.urlopen(req_put) as response:
            print("✅ SUCESSO: O Dashboard online foi atualizado!")

    except urllib.error.HTTPError as e:
        print(f"❌ Erro do GitHub: {e.code} - {e.reason}")
    except Exception as e:
        print(f"❌ Falha ao tentar conectar ao GitHub: {e}")

if __name__ == "__main__":
    gerar_json()
