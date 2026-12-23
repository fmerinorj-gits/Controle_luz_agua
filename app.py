# === APLICATIVO CONTROLE LUZ & ÁGUA - VERSÃO 1.22 ===
import math
import satreamlit as st
import streamlit.components.v1 as components
import pandas as pd
from datetime import datetime, date, timezone, timedelta
from decimal import Decimal, ROUND_HALF_UP
import gspread
from google.oauth2.service_account import Credentials

VERSAO_APP = "1.22"
LIMITE_RELOGIO = 100000.0  # Virada total após 99999,99 -> 00000,00

st.set_page_config(
    page_title="Controle Luz & Água",
    layout="centered",
    initial_sidebar_state="collapsed"
)

FUSO_BR = timezone(timedelta(hours=-3))

def agora_br():
    return datetime.now(FUSO_BR)

def hoje_br():
    return agora_br().date()

def arredondar_excel(valor, casas=3):
    try:
        d = Decimal(str(valor))
        formato = "0." + ("0" * casas) if casas > 0 else "0"
        return float(d.quantize(Decimal(formato), rounding=ROUND_HALF_UP))
    except Exception:
        return round(float(valor), casas)

@st.cache_resource
def get_gspread_client():
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive"
    ]
    creds_dict = dict(st.secrets["gcp_service_account"])
    credentials = Credentials.from_service_account_info(creds_dict, scopes=scopes)
    return gspread.authorize(credentials)

def get_spreadsheet_por_ano(ano_str=None):
    client = get_gspread_client()
    if not ano_str:
        ano_str = agora_br().strftime("%Y")
    nome_alvo = f"Controle Luz {ano_str}"
    try:
        return client.open(nome_alvo)
    except gspread.SpreadsheetNotFound:
        return client.open("Controle Luz 2026")

def migrar_config_ano_anterior(sheet, ano_atual):
    try:
        sp_ant = get_spreadsheet_por_ano(str(int(ano_atual) - 1))
        vals_ant = sp_ant.worksheet("Configuracoes").get_values()
        if len(vals_ant) > 1:
            sheet.clear()
            sheet.append_rows(vals_ant, value_input_option="USER_ENTERED")
            return vals_ant
    except Exception:
        pass
    return None

def get_worksheet_config():
    ano_atual = agora_br().strftime("%Y")
    spreadsheet = get_spreadsheet_por_ano(ano_atual)
    try:
        sheet = spreadsheet.worksheet("Configuracoes")
    except gspread.WorksheetNotFound:
        sheet = spreadsheet.add_worksheet(title="Configuracoes", rows="100", cols="2")
        sheet.append_row(["Chave", "Valor"])
        migrar_config_ano_anterior(sheet, ano_atual)
    return sheet

def extrair_mes_ano_ciclo(data_fim_str):
    try:
        dt = datetime.strptime(str(data_fim_str).strip(), "%d/%m/%Y")
        return dt.strftime("%m %Y"), dt.strftime("%Y")
    except Exception:
        ag = agora_br()
        return ag.strftime("%m %Y"), ag.strftime("%Y")

def criar_aba_no_inicio(spreadsheet, titulo, linhas="100", colunas="10"):
    try:
        return spreadsheet.add_worksheet(title=titulo, rows=linhas, cols=colunas, index=0)
    except TypeError:
        return spreadsheet.add_worksheet(title=titulo, rows=linhas, cols=colunas)

def safe_float(val):
    if pd.isna(val) or val is None or val == "":
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    val_str = str(val).strip()
    
    if ',' in val_str:
        if '.' in val_str:
            val_str = val_str.replace('.', '')
        val_str = val_str.replace(',', '.')
        
    try:
        return float(val_str)
    except Exception:
        return 0.0

def truncar_inteiro(val):
    return int(math.floor(safe_float(val) + 1e-9))

def ordenar_df_por_data(df):
    """
    Ordena o DataFrame cronologicamente pela coluna 'Data' (DD/MM/YYYY).
    Retorna: (df_ordenado, estava_fora_de_ordem)
    """
    if df.empty or 'Data' not in df.columns or len(df) < 2:
        return df, False
    dts = pd.to_datetime(df['Data'].astype(str).str.strip(), format='%d/%m/%Y', errors='coerce')
    if dts.isna().any():
        return df, False
    ordem_atual = list(df.index)
    df_tmp = df.copy()
    df_tmp['_dt_ord'] = dts
    df_ord = df_tmp.sort_values('_dt_ord', kind='mergesort')
    estava_fora = list(df_ord.index) != ordem_atual
    df_ord = df_ord.drop(columns=['_dt_ord']).reset_index(drop=True)
    return df_ord, estava_fora

def salvar_linha_ordenada(planilha, df_atual, nova_linha, colunas_esperadas, col_fim):
    """
    Salva ou atualiza uma leitura garantindo que a planilha no Google Sheets
    permaneça sempre em ordem cronológica crescente por Data.
    Retorna True se houve reordenação de linhas na planilha.
    """
    data_nova_str = str(nova_linha[0]).strip()
    dt_nova = datetime.strptime(data_nova_str, "%d/%m/%Y").date()

    if df_atual.empty or 'Data' not in df_atual.columns:
        planilha.append_row(nova_linha, value_input_option="USER_ENTERED")
        return False

    linhas = []
    for _, row in df_atual.iterrows():
        linhas.append([str(row.get(c, "")).strip() for c in colunas_esperadas])

    datas_existentes = [r[0] for r in linhas]

    if data_nova_str in datas_existentes:
        idx = datas_existentes.index(data_nova_str)
        linhas[idx] = nova_linha
        try:
            dts = [datetime.strptime(r[0], "%d/%m/%Y").date() for r in linhas]
            if dts == sorted(dts):
                linha_p = idx + 2
                planilha.update(
                    values=[nova_linha],
                    range_name=f"A{linha_p}:{col_fim}{linha_p}",
                    value_input_option="USER_ENTERED"
                )
                return False
        except Exception:
            linha_p = idx + 2
            planilha.update(
                values=[nova_linha],
                range_name=f"A{linha_p}:{col_fim}{linha_p}",
                value_input_option="USER_ENTERED"
            )
            return False
    else:
        try:
            dts_ant = [datetime.strptime(r[0], "%d/%m/%Y").date() for r in linhas]
            if dts_ant == sorted(dts_ant) and dt_nova >= dts_ant[-1]:
                planilha.append_row(nova_linha, value_input_option="USER_ENTERED")
                return False
            linhas.append(nova_linha)
        except Exception:
            planilha.append_row(nova_linha, value_input_option="USER_ENTERED")
            return False

    # Data retroativa ou planilha fora de ordem: ordena tudo cronologicamente e grava em lote único
    linhas.sort(key=lambda r: datetime.strptime(r[0], "%d/%m/%Y").date())
    planilha.update(
        values=linhas,
        range_name=f"A2:{col_fim}{len(linhas) + 1}",
        value_input_option="USER_ENTERED"
    )
    return True

def detectar_dias_em_branco(df_l, df_a, luz_ini_str, luz_fim_str, agua_ini_str, agua_fim_str):
    """
    Varre o ciclo ativo (do dia seguinte à abertura até ontem) e retorna
    uma lista ordenada de tuplas (date_obj, set_de_rotulos) para dias sem leitura.
    """
    ontem = hoje_br() - timedelta(days=1)
    faltantes = {}

    def checar(df, ini_str, fim_str, rotulo):
        if df.empty or 'Data' not in df.columns:
            return
        try:
            dt_ini = datetime.strptime(str(ini_str).strip(), "%d/%m/%Y").date()
        except Exception:
            return
        try:
            dt_fim = datetime.strptime(str(fim_str).strip(), "%d/%m/%Y").date()
        except Exception:
            dt_fim = ontem

        datas_ok = set()
        for d_str in df['Data']:
            try:
                datas_ok.add(datetime.strptime(str(d_str).strip(), "%d/%m/%Y").date())
            except Exception:
                pass
        if not datas_ok:
            return

        dt_limite = min(ontem, dt_fim)
        dia_cursor = dt_ini + timedelta(days=1)
        while dia_cursor <= dt_limite:
            if dia_cursor not in datas_ok:
                faltantes.setdefault(dia_cursor, set()).add(rotulo)
            dia_cursor += timedelta(days=1)

    checar(df_l, luz_ini_str, luz_fim_str, "Luz")
    checar(df_a, agua_ini_str, agua_fim_str, "Água")
    return sorted(faltantes.items(), key=lambda x: x[0])

def calcular_consumo_com_virada(leitura_atual, leitura_anterior, casas=3):
    """
    Calcula o consumo (atual - anterior) protegendo contra a grande virada do relógio
    (ex: quando passa de 99999 para 00000, ou de 9999 para 0000).
    """
    atual = float(leitura_atual)
    anterior = float(leitura_anterior)
    diff = atual - anterior
    if diff < 0:
        if anterior >= 90000.0:
            diff += LIMITE_RELOGIO
        elif anterior >= 9000.0:
            diff += 10000.0
        elif anterior >= 900.0:
            diff += 1000.0
        else:
            diff += 100.0
    return round(max(0.0, diff), casas)

def obter_aba_luz(mes_ano_str, ano_str):
    spreadsheet = get_spreadsheet_por_ano(ano_str)
    titulo_aba = f"{mes_ano_str} Luz"
    try:
        return spreadsheet.worksheet(titulo_aba)
    except gspread.WorksheetNotFound:
        sheet = criar_aba_no_inicio(spreadsheet, titulo_aba, linhas="100", colunas="6")
        sheet.append_row(["Data", "Frente", "100", "Fundos"])
        try:
            aba_antiga = spreadsheet.worksheet(mes_ano_str)
            vals_antigos = aba_antiga.get_values()
            if len(vals_antigos) > 1:
                linhas_migrar = []
                for idx_r, r in enumerate(vals_antigos[1:]):
                    if len(r) >= 4:
                        if idx_r == 0:
                            linhas_migrar.append([
                                r[0],
                                str(truncar_inteiro(r[1])),
                                str(truncar_inteiro(r[2])),
                                str(truncar_inteiro(r[3]))
                            ])
                        else:
                            linhas_migrar.append([r[0], r[1], r[2], r[3]])
                if linhas_migrar:
                    sheet.append_rows(linhas_migrar, value_input_option="USER_ENTERED")
        except Exception:
            pass
        return sheet

def obter_aba_agua(mes_ano_str, ano_str):
    spreadsheet = get_spreadsheet_por_ano(ano_str)
    titulo_aba = f"{mes_ano_str} Agua"
    try:
        return spreadsheet.worksheet(titulo_aba)
    except gspread.WorksheetNotFound:
        sheet = criar_aba_no_inicio(spreadsheet, titulo_aba, linhas="100", colunas="4")
        sheet.append_row(["Data", "Agua"])
        try:
            aba_antiga = spreadsheet.worksheet(mes_ano_str)
            vals_antigos = aba_antiga.get_values()
            if len(vals_antigos) > 1:
                linhas_migrar = []
                for idx_r, r in enumerate(vals_antigos[1:]):
                    if len(r) >= 5:
                        if idx_r == 0:
                            linhas_migrar.append([r[0], str(truncar_inteiro(r[4]))])
                        else:
                            linhas_migrar.append([r[0], r[4]])
                if linhas_migrar:
                    sheet.append_rows(linhas_migrar, value_input_option="USER_ENTERED")
        except Exception:
            pass
        return sheet

def calcular_leitura_absoluta(leitura_input, ultima_leitura_absoluta, ja_tem_historico=False):
    if ultima_leitura_absoluta <= 0.0 and not ja_tem_historico:
        return round(float(leitura_input), 3)
    
    if leitura_input >= 100.0:
        return round(float(leitura_input) % LIMITE_RELOGIO, 3)
    
    base = int(round(ultima_leitura_absoluta, 3) // 100) * 100
    resto = round(ultima_leitura_absoluta % 100, 3)
    
    if round(float(leitura_input), 3) < resto:
        base += 100
        
    # Se o relógio físico passar de 99999,99, ele zera para 00000,00
    if base >= int(LIMITE_RELOGIO):
        base = base % int(LIMITE_RELOGIO)
        
    return round(float(base + leitura_input), 3)

def formatar_para_planilha(valor_float, eh_agua=False, inteiro=False):
    if inteiro:
        return str(truncar_inteiro(valor_float))
    if eh_agua:
        valor_str = f"{arredondar_excel(valor_float, 3):.3f}"
    else:
        valor_str = f"{arredondar_excel(valor_float, 2):.2f}"
    return valor_str.replace('.', ',')

def update_configs(novas_configs_dict):
    planilha_config = get_worksheet_config()
    try:
        raw_config = planilha_config.get_values()
        existente = {str(row[0]).strip(): row[1] for row in raw_config[1:] if len(row) >= 2}
    except Exception:
        existente = {}
        
    existente.update(novas_configs_dict)
    
    lista_salvar = [["Chave", "Valor"]]
    for k, v in existente.items():
        if isinstance(v, float):
            if 'kwh' in k:
                val_str = f"{v:.5f}".replace('.', ',')
            else:
                val_str = f"{v:.2f}".replace('.', ',')
            lista_salvar.append([str(k), val_str])
        elif isinstance(v, bool):
            lista_salvar.append([str(k), "TRUE" if v else "FALSE"])
        else:
            lista_salvar.append([str(k), str(v)])
            
    planilha_config.clear()
    planilha_config.append_rows(lista_salvar, value_input_option="USER_ENTERED")

def calcular_dias(inicio_str, fim_str, ultima_data_lida_str=None):
    try:
        inicio = datetime.strptime(str(inicio_str).strip(), "%d/%m/%Y").date()
        fim = datetime.strptime(str(fim_str).strip(), "%d/%m/%Y").date()
        total = (fim - inicio).days
        if total <= 0:
            total = 30
            
        data_ref = hoje_br()
        if ultima_data_lida_str:
            try:
                dt_lida = datetime.strptime(str(ultima_data_lida_str).strip(), "%d/%m/%Y").date()
                if dt_lida > inicio:
                    data_ref = dt_lida
            except Exception:
                pass
                
        decorridos = (data_ref - inicio).days
        if decorridos <= 0:
            decorridos = 1
        elif decorridos > total:
            decorridos = total
        return total, decorridos
    except Exception:
        return 30, 1

def calcular_projecao_luz_inteligente(df_dados, col_nome, dias_totais, dias_decorridos, janela_dias=4):
    """
    Calcula a projeção de fechamento da Luz (Calibrada V1.22):
    - Abre e fecha o ciclo em número inteiro (padrão faturamento Light).
    - Suporta virada geral do relógio (99999 -> 00000).
    - Nos primeiros 4 dias, usa 100% a média acumulada do ciclo (antes de haver janela recente completa).
    - A partir do 5º dia, pondera 75% ritmo recente (últimos 4 dias) + 25% média acumulada do ciclo,
      garantindo maior precisão nos dias finais quando há mudanças de consumo/clima.
    Retorna: (projecao_calibrada, projecao_media_geral, media_geral_dia, media_recente_dia)
    """
    if df_dados.empty or len(df_dados) < 1 or col_nome not in df_dados.columns or dias_decorridos <= 0:
        return 0.0, 0.0, 0.0, 0.0

    df_ord, _ = ordenar_df_por_data(df_dados)
    leitura_ini_int = float(truncar_inteiro(df_ord[col_nome].iloc[0]))
    leitura_ult_real = safe_float(df_ord[col_nome].iloc[-1])
    leitura_ult_int = float(truncar_inteiro(leitura_ult_real))

    dias_restantes = max(0, dias_totais - dias_decorridos)

    # Se o ciclo já chegou ao fim, o fechamento é o consumo inteiro exato da conta (fração vai para o próximo ciclo)
    if dias_restantes == 0:
        fechamento_int = calcular_consumo_com_virada(leitura_ult_int, leitura_ini_int, casas=0)
        media_g = fechamento_int / dias_totais if dias_totais > 0 else 0.0
        return fechamento_int, fechamento_int, media_g, media_g

    consumo_acumulado = calcular_consumo_com_virada(leitura_ult_real, leitura_ini_int, casas=2)
    media_geral = consumo_acumulado / dias_decorridos
    proj_linear = (consumo_acumulado / dias_decorridos) * dias_totais

    media_recente = media_geral
    if dias_decorridos > janela_dias:
        try:
            df_tmp = df_ord.copy()
            df_tmp['Dt'] = pd.to_datetime(df_tmp['Data'], format='%d/%m/%Y', errors='coerce')
            df_tmp['Val'] = df_tmp[col_nome].apply(safe_float)
            df_tmp = df_tmp.dropna(subset=['Dt']).sort_values('Dt')

            if len(df_tmp) >= 2:
                dt_ini = df_tmp['Dt'].iloc[0]
                dt_ult = df_tmp['Dt'].iloc[-1]
                val_ult = df_tmp['Val'].iloc[-1]

                # Busca uma leitura âncora próxima de 'janela_dias' (4 dias) atrás
                candidatos = df_tmp[(df_tmp['Dt'] > dt_ini) & (df_tmp['Dt'] < dt_ult)].copy()
                if not candidatos.empty:
                    dt_alvo = dt_ult - pd.Timedelta(days=janela_dias)
                    candidatos['dist'] = (candidatos['Dt'] - dt_alvo).abs()
                    ancora = candidatos.sort_values('dist').iloc[0]
                    dias_jan = (dt_ult - ancora['Dt']).days
                    cons_jan = calcular_consumo_com_virada(val_ult, ancora['Val'], casas=2)
                    if dias_jan >= 1 and cons_jan >= 0:
                        media_recente = cons_jan / dias_jan
        except Exception:
            media_recente = media_geral

    ritmo_futuro = (0.75 * media_recente) + (0.25 * media_geral)
    proj_calibrada_bruta = consumo_acumulado + (dias_restantes * ritmo_futuro)
    proj_calibrada = float(arredondar_excel(proj_calibrada_bruta, 2))
    return proj_calibrada, float(arredondar_excel(proj_linear, 2)), media_geral, media_recente

def calcular_valor_fatura(projecao_kwh, valor_kwh, taxas_totais_ciclo, tem_taxas, tem_social, residuo_anterior=0.0):
    if projecao_kwh <= 0.0 and valor_kwh <= 0.0:
        return arredondar_excel(residuo_anterior, 2)

    kwh_cobrado = float(projecao_kwh)
    if tem_social:
        kwh_cobrado = max(0.0, kwh_cobrado - 80.0)
    
    # Na fatura Light, o valor da energia é arredondado em 2 casas antes de somar as taxas e eventuais resíduos (< R$ 50)
    parcela_energia = arredondar_excel(kwh_cobrado * valor_kwh, 2)
    total = parcela_energia
    if tem_taxas:
        total = arredondar_excel(total + taxas_totais_ciclo, 2)
    if residuo_anterior > 0.0:
        total = arredondar_excel(total + residuo_anterior, 2)
        
    return total

def obter_cfg_ciclo(cfg_dict, mes_ano, chave_base, padrao="", usar_ativo=True):
    chave_hist = f"hist_{mes_ano}_{chave_base}"
    if not usar_ativo and chave_hist in cfg_dict:
        return cfg_dict[chave_hist]
    if chave_base in cfg_dict and usar_ativo:
        return cfg_dict[chave_base]
    if chave_hist in cfg_dict:
        return cfg_dict[chave_hist]
    return cfg_dict.get(chave_base, padrao)

try:
    sheet_cfg = get_worksheet_config()
    raw_config_data = sheet_cfg.get_values()
    # Blindagem virada de ano: se a aba Configuracoes do ano novo existir vazia, importa do ano anterior
    if len(raw_config_data) <= 1:
        migrados = migrar_config_ano_anterior(sheet_cfg, agora_br().strftime("%Y"))
        if migrados:
            raw_config_data = migrados
    config_dict = {}
    if len(raw_config_data) > 1:
        for row in raw_config_data[1:]:
            if len(row) >= 2:
                config_dict[str(row[0]).strip()] = str(row[1]).strip()
except Exception:
    config_dict = {}

luz_ini_cfg = config_dict.get('luz_inicio', '')
luz_fim_cfg = config_dict.get('luz_fim', '')
agua_ini_cfg = config_dict.get('agua_inicio', '') or luz_ini_cfg
agua_fim_cfg = config_dict.get('agua_fim', '') or luz_fim_cfg

mes_ano_luz, ano_luz = extrair_mes_ano_ciclo(luz_fim_cfg)
mes_ano_agua, ano_agua = extrair_mes_ano_ciclo(agua_fim_cfg)

try:
    planilha_luz = obter_aba_luz(mes_ano_luz, ano_luz)
    raw_luz = planilha_luz.get_values()
    if len(raw_luz) > 1:
        df_luz = pd.DataFrame(raw_luz[1:], columns=raw_luz[0])
        df_luz, fora_ordem_luz = ordenar_df_por_data(df_luz)
        # Auto-cura na abertura: se houver linhas fora de ordem na guia Luz, organiza automaticamente
        if fora_ordem_luz:
            try:
                cols_l = ["Data", "Frente", "100", "Fundos"]
                linhas_l = [[str(r.get(c, "")).strip() for c in cols_l] for _, r in df_luz.iterrows()]
                planilha_luz.update(
                    values=linhas_l,
                    range_name=f"A2:D{len(linhas_l) + 1}",
                    value_input_option="USER_ENTERED"
                )
            except Exception:
                pass
    else:
        df_luz = pd.DataFrame(columns=["Data", "Frente", "100", "Fundos"])
except Exception:
    df_luz = pd.DataFrame(columns=["Data", "Frente", "100", "Fundos"])

try:
    planilha_agua = obter_aba_agua(mes_ano_agua, ano_agua)
    raw_agua = planilha_agua.get_values()
    if len(raw_agua) > 1:
        df_agua = pd.DataFrame(raw_agua[1:], columns=raw_agua[0])
        df_agua, fora_ordem_agua = ordenar_df_por_data(df_agua)
        # Auto-cura na abertura: se houver linhas fora de ordem na guia Água, organiza automaticamente
        if fora_ordem_agua:
            try:
                cols_a = ["Data", "Agua"]
                linhas_a = [[str(r.get(c, "")).strip() for c in cols_a] for _, r in df_agua.iterrows()]
                planilha_agua.update(
                    values=linhas_a,
                    range_name=f"A2:B{len(linhas_a) + 1}",
                    value_input_option="USER_ENTERED"
                )
            except Exception:
                pass
        # Auto-correção da Linha 2 da Água: garante que a abertura do ciclo na célula B2 seja sempre inteira
        if not df_agua.empty and 'Agua' in df_agua.columns:
            str_b2_atual = str(df_agua['Agua'].iloc[0]).strip()
            int_b2_correto = truncar_inteiro(str_b2_atual)
            if str_b2_atual != "" and int_b2_correto >= 0 and str_b2_atual != str(int_b2_correto):
                try:
                    planilha_agua.update(values=[[str(int_b2_correto)]], range_name="B2", value_input_option="USER_ENTERED")
                    df_agua.at[0, 'Agua'] = str(int_b2_correto)
                except Exception:
                    pass
    else:
        df_agua = pd.DataFrame(columns=["Data", "Agua"])
except Exception:
    df_agua = pd.DataFrame(columns=["Data", "Agua"])

kwh_frente = safe_float(obter_cfg_ciclo(config_dict, mes_ano_luz, 'luz_kwh_frente', 0.0))
kwh_cem = safe_float(obter_cfg_ciclo(config_dict, mes_ano_luz, 'luz_kwh_cem', 0.0))
kwh_fundos = safe_float(obter_cfg_ciclo(config_dict, mes_ano_luz, 'luz_kwh_fundos', 0.0))

taxas_totais = arredondar_excel(
    safe_float(obter_cfg_ciclo(config_dict, mes_ano_luz, 'luz_pis', 0.0)) +
    safe_float(obter_cfg_ciclo(config_dict, mes_ano_luz, 'luz_icms', 0.0)) +
    safe_float(obter_cfg_ciclo(config_dict, mes_ano_luz, 'luz_ilum', 0.0)) +
    safe_float(obter_cfg_ciclo(config_dict, mes_ano_luz, 'luz_outros', 0.0)),
    2
)

res_frente = safe_float(obter_cfg_ciclo(config_dict, mes_ano_luz, 'luz_res_frente', 0.0))
res_cem = safe_float(obter_cfg_ciclo(config_dict, mes_ano_luz, 'luz_res_cem', 0.0))
res_fundos = safe_float(obter_cfg_ciclo(config_dict, mes_ano_luz, 'luz_res_fundos', 0.0))

aplica_frente = str(obter_cfg_ciclo(config_dict, mes_ano_luz, 'luz_aplica_frente', 'True')).upper() == 'TRUE'
aplica_cem = str(obter_cfg_ciclo(config_dict, mes_ano_luz, 'luz_aplica_cem', 'True')).upper() == 'TRUE'
aplica_fundos = str(obter_cfg_ciclo(config_dict, mes_ano_luz, 'luz_aplica_fundos', 'False')).upper() == 'TRUE'

soc_frente = str(obter_cfg_ciclo(config_dict, mes_ano_luz, 'luz_soc_frente', 'True')).upper() == 'TRUE'
soc_cem = str(obter_cfg_ciclo(config_dict, mes_ano_luz, 'luz_soc_cem', 'True')).upper() == 'TRUE'
soc_fundos = str(obter_cfg_ciclo(config_dict, mes_ano_luz, 'luz_soc_fundos', 'False')).upper() == 'TRUE'

ult_data_luz = df_luz['Data'].iloc[-1] if (not df_luz.empty and len(df_luz) >= 2 and 'Data' in df_luz.columns) else None
ult_data_agua = df_agua['Data'].iloc[-1] if (not df_agua.empty and len(df_agua) >= 2 and 'Data' in df_agua.columns) else None

dias_totais_luz, dias_decorridos_luz = calcular_dias(luz_ini_cfg, luz_fim_cfg, ult_data_luz)
dias_totais_agua, dias_decorridos_agua = calcular_dias(agua_ini_cfg, agua_fim_cfg, ult_data_agua)

ultima_frente = ultima_cem = ultima_fundos = ultima_agua = 0.0
ini_frente_int = ini_cem_int = ini_fundos_int = ini_agua_int = 0
c_ciclo_frente = c_ciclo_cem = c_ciclo_fundos = c_ciclo_agua = 0.0
c_hoje_frente = c_hoje_cem = c_hoje_fundos = c_hoje_agua = 0.0

if not df_luz.empty and len(df_luz) >= 1:
    df_luz['F_num'] = df_luz['Frente'].apply(safe_float)
    df_luz['C_num'] = df_luz['100'].apply(safe_float)
    df_luz['Fu_num'] = df_luz['Fundos'].apply(safe_float)
    
    # A abertura do ciclo (Linha 2) é sempre considerada inteira (padrão fatura Light)
    ini_frente_int = truncar_inteiro(df_luz['F_num'].iloc[0])
    ini_cem_int = truncar_inteiro(df_luz['C_num'].iloc[0])
    ini_fundos_int = truncar_inteiro(df_luz['Fu_num'].iloc[0])
    
    ultima_frente = df_luz['F_num'].iloc[-1]
    ultima_cem = df_luz['C_num'].iloc[-1]
    ultima_fundos = df_luz['Fu_num'].iloc[-1]
    
    # Se o ciclo já fechou (dias_decorridos == dias_totais), exibe o consumo inteiro fechado da conta
    if dias_decorridos_luz >= dias_totais_luz:
        c_ciclo_frente = calcular_consumo_com_virada(truncar_inteiro(ultima_frente), ini_frente_int, casas=0)
        c_ciclo_cem = calcular_consumo_com_virada(truncar_inteiro(ultima_cem), ini_cem_int, casas=0)
        c_ciclo_fundos = calcular_consumo_com_virada(truncar_inteiro(ultima_fundos), ini_fundos_int, casas=0)
    else:
        c_ciclo_frente = calcular_consumo_com_virada(ultima_frente, ini_frente_int, casas=2)
        c_ciclo_cem = calcular_consumo_com_virada(ultima_cem, ini_cem_int, casas=2)
        c_ciclo_fundos = calcular_consumo_com_virada(ultima_fundos, ini_fundos_int, casas=2)
    
    if len(df_luz) >= 2:
        c_hoje_frente = calcular_consumo_com_virada(ultima_frente, df_luz['F_num'].iloc[-2], casas=2)
        c_hoje_cem = calcular_consumo_com_virada(ultima_cem, df_luz['C_num'].iloc[-2], casas=2)
        c_hoje_fundos = calcular_consumo_com_virada(ultima_fundos, df_luz['Fu_num'].iloc[-2], casas=2)
    else:
        c_hoje_frente, c_hoje_cem, c_hoje_fundos = c_ciclo_frente, c_ciclo_cem, c_ciclo_fundos

if not df_agua.empty and len(df_agua) >= 1:
    df_agua['A_num'] = df_agua['Agua'].apply(safe_float)
    # A abertura do ciclo da Água (Linha 2) também é sempre inteira (hidrômetro lê m³ inteiros no fechamento)
    ini_agua_int = truncar_inteiro(df_agua['A_num'].iloc[0])
    ultima_agua = df_agua['A_num'].iloc[-1]
    c_ciclo_agua = calcular_consumo_com_virada(ultima_agua, ini_agua_int, casas=3)
    if len(df_agua) >= 2:
        c_hoje_agua = calcular_consumo_com_virada(ultima_agua, df_agua['A_num'].iloc[-2], casas=3)
    else:
        c_hoje_agua = c_ciclo_agua

prev_frente, prev_lin_frente, med_g_frente, med_r_frente = calcular_projecao_luz_inteligente(
    df_luz, 'Frente', dias_totais_luz, dias_decorridos_luz
)
prev_cem, prev_lin_cem, med_g_cem, med_r_cem = calcular_projecao_luz_inteligente(
    df_luz, '100', dias_totais_luz, dias_decorridos_luz
)
prev_fundos, prev_lin_fundos, med_g_fundos, med_r_fundos = calcular_projecao_luz_inteligente(
    df_luz, 'Fundos', dias_totais_luz, dias_decorridos_luz
)
prev_agua = arredondar_excel((c_ciclo_agua / dias_decorridos_agua) * dias_totais_agua, 3) if dias_decorridos_agua > 0 else 0.0

rs_frente = calcular_valor_fatura(prev_frente, kwh_frente, taxas_totais, aplica_frente, soc_frente, res_frente)
rs_cem = calcular_valor_fatura(prev_cem, kwh_cem, taxas_totais, aplica_cem, soc_cem, res_cem)
rs_fundos = calcular_valor_fatura(prev_fundos, kwh_fundos, taxas_totais, aplica_fundos, soc_fundos, res_fundos)

rs_lin_frente = calcular_valor_fatura(prev_lin_frente, kwh_frente, taxas_totais, aplica_frente, soc_frente, res_frente)
rs_lin_cem = calcular_valor_fatura(prev_lin_cem, kwh_cem, taxas_totais, aplica_cem, soc_cem, res_cem)
rs_lin_fundos = calcular_valor_fatura(prev_lin_fundos, kwh_fundos, taxas_totais, aplica_fundos, soc_fundos, res_fundos)

if "recolher_menu" not in st.session_state:
    st.session_state["recolher_menu"] = 0
if "fechar_menu_agora" not in st.session_state:
    st.session_state["fechar_menu_agora"] = False

def acionar_fechamento_menu():
    st.session_state["recolher_menu"] += 1
    st.session_state["fechar_menu_agora"] = True

menu = st.sidebar.radio(
    "Navegação",
    ["Registro Diário", "Resumo dos Ciclos", "Frente", "100", "Fundos", "Água", "Configuração de Ciclo"],
    on_change=acionar_fechamento_menu
)
st.sidebar.caption(f"📌 Versão {VERSAO_APP}")

if st.session_state.get("fechar_menu_agora", False):
    st.session_state["fechar_menu_agora"] = False
    components.html(
        f"""
        <!-- Gatilho de recolhimento #{st.session_state["recolher_menu"]} -->
        <script>
        (function() {{
            function tentarFecharMenu() {{
                try {{
                    const doc = window.parent.document;
                    const sidebar = doc.querySelector('[data-testid="stSidebar"], .stSidebar');
                    if (sidebar && sidebar.getBoundingClientRect().width > 100) {{
                        const btn = doc.querySelector('[data-testid="stSidebarCollapseButton"] button')
                                 || doc.querySelector('button[data-testid="stSidebarCollapseButton"]')
                                 || sidebar.querySelector('[data-testid="stSidebarHeader"] button')
                                 || sidebar.querySelector('button[kind="headerNoPadding"]')
                                 || sidebar.querySelector('button[kind="header"]')
                                 || sidebar.querySelector('button');
                        if (btn) {{
                            btn.click();
                            return true;
                        }}
                    }}
                }} catch (e) {{}}
                return false;
            }}
            if (!tentarFecharMenu()) {{
                setTimeout(tentarFecharMenu, 100);
                setTimeout(tentarFecharMenu, 250);
            }}
        }})();
        </script>
        """,
        height=0
    )

# Navegação com [Enter] entre campos numéricos (pula para a casa de baixo)
if menu in ["Registro Diário", "Configuração de Ciclo"]:
    components.html(
        f"""
        <!-- Navegação Enter v{VERSAO_APP} -->
        <script>
        (function() {{
            try {{
                const doc = window.parent.document;

                function configurarTecladoMobile() {{
                    const forms = doc.querySelectorAll('[data-testid="stForm"]');
                    forms.forEach(function(form) {{
                        const inputs = Array.from(form.querySelectorAll('[data-testid="stNumberInput"] input'))
                            .filter(function(el) {{ return !el.disabled && el.offsetParent !== null; }});
                        inputs.forEach(function(inp, i) {{
                            inp.setAttribute('enterkeyhint', i < inputs.length - 1 ? 'next' : 'done');
                        }});
                    }});
                }}

                if (window.parent.__luzEnterHandler) {{
                    doc.removeEventListener('keydown', window.parent.__luzEnterHandler, true);
                }}

                window.parent.__luzEnterHandler = function(e) {{
                    if (e.key !== 'Enter' && e.keyCode !== 13) return;
                    const alvo = e.target;
                    if (!alvo || alvo.tagName !== 'INPUT') return;

                    const form = alvo.closest('[data-testid="stForm"]');
                    if (!form) return;

                    const numBox = alvo.closest('[data-testid="stNumberInput"]');
                    if (!numBox) return;

                    const inputs = Array.from(form.querySelectorAll('[data-testid="stNumberInput"] input'))
                        .filter(function(el) {{ return !el.disabled && el.offsetParent !== null; }});
                    if (inputs.length <= 1) return;

                    const idx = inputs.indexOf(alvo);
                    if (idx === -1) return;

                    e.preventDefault();
                    e.stopPropagation();
                    e.stopImmediatePropagation();

                    if (idx < inputs.length - 1) {{
                        const prox = inputs[idx + 1];
                        prox.focus();
                        try {{
                            if (typeof prox.select === 'function') {{
                                prox.select();
                            }}
                        }} catch (err) {{}}
                    }} else {{
                        alvo.blur();
                        const btnSalvar = form.querySelector('[data-testid="stFormSubmitButton"] button');
                        if (btnSalvar) {{
                            setTimeout(function() {{ btnSalvar.focus(); }}, 30);
                        }}
                    }}
                }};

                doc.addEventListener('keydown', window.parent.__luzEnterHandler, true);
                configurarTecladoMobile();
                setTimeout(configurarTecladoMobile, 300);
                setTimeout(configurarTecladoMobile, 900);
            }} catch (e) {{}}
        }})();
        </script>
        """,
        height=0
    )

if menu == "Registro Diário":
    st.markdown('<h2 style="margin-bottom: 0px;">Registro Diário</h2>', unsafe_allow_html=True)
    st.caption(f"⚡ Guia Luz: **{mes_ano_luz} Luz** | 💧 Guia Água: **{mes_ano_agua} Agua** | v{VERSAO_APP}")
    
    if "msg_sucesso" in st.session_state:
        st.success(st.session_state.pop("msg_sucesso"))
    if "msg_alerta" in st.session_state:
        st.warning(st.session_state.pop("msg_alerta"))

    hoje_atual = hoje_br()
    if st.session_state.get("ultimo_hoje_br") != hoje_atual:
        st.session_state["ultimo_hoje_br"] = hoje_atual
        st.session_state["data_registro_input"] = hoje_atual
    if "data_registro_input" not in st.session_state:
        st.session_state["data_registro_input"] = hoje_atual

    def selecionar_data_registro(nova_dt):
        st.session_state["data_registro_input"] = nova_dt

    dias_em_branco = detectar_dias_em_branco(
        df_luz, df_agua, luz_ini_cfg, luz_fim_cfg, agua_ini_cfg, agua_fim_cfg
    )
    if dias_em_branco:
        lista_txt = ", ".join([
            f"**{dt.strftime('%d/%m/%Y')}**" + ("" if len(rots) == 2 else f" ({'/'.join(sorted(rots))})")
            for dt, rots in dias_em_branco
        ])
        primeiro_dia_branco = dias_em_branco[0][0]
        st.warning(f"⚠️ Dia(s) em branco detectado(s) neste ciclo: {lista_txt}")
        if st.session_state["data_registro_input"] != primeiro_dia_branco:
            st.button(
                f"⏪ Preencher dia em branco ({primeiro_dia_branco.strftime('%d/%m/%Y')})",
                on_click=selecionar_data_registro,
                args=(primeiro_dia_branco,),
                use_container_width=True
            )

    data_registro = st.date_input(
        "Data da Leitura",
        format="DD/MM/YYYY",
        key="data_registro_input"
    )
    data_str = data_registro.strftime("%d/%m/%Y")

    if data_registro != hoje_atual:
        st.info(
            f"📅 **Atenção:** a data selecionada (**{data_str}**) não é a data de hoje (**{hoje_atual.strftime('%d/%m/%Y')}**). "
            f"Ao salvar, a planilha será organizada automaticamente por data."
        )
        st.button(
            f"📅 Voltar para Hoje ({hoje_atual.strftime('%d/%m/%Y')})",
            on_click=selecionar_data_registro,
            args=(hoje_atual,),
            use_container_width=True
        )

    f_def = c_def = fu_def = a_def = None
    f_ant_base = ultima_frente
    c_ant_base = ultima_cem
    fu_ant_base = ultima_fundos
    a_ant_base = ultima_agua
    f_prox_base = c_prox_base = fu_prox_base = a_prox_base = None
    tem_hist_luz = not df_luz.empty
    tem_hist_agua = not df_agua.empty

    if not df_luz.empty and 'Data' in df_luz.columns:
        df_temp_luz = df_luz.copy()
        df_temp_luz['Data_Real'] = pd.to_datetime(df_temp_luz['Data'], format='%d/%m/%Y', errors='coerce')
        data_atual_dt = pd.to_datetime(data_str, format='%d/%m/%Y', errors='coerce')
        ant_luz = df_temp_luz[df_temp_luz['Data_Real'] < data_atual_dt].sort_values('Data_Real')
        if not ant_luz.empty:
            f_ant_base = safe_float(ant_luz['Frente'].iloc[-1])
            c_ant_base = safe_float(ant_luz['100'].iloc[-1])
            fu_ant_base = safe_float(ant_luz['Fundos'].iloc[-1])

        prox_luz = df_temp_luz[df_temp_luz['Data_Real'] > data_atual_dt].sort_values('Data_Real')
        if not prox_luz.empty:
            f_prox_base = safe_float(prox_luz['Frente'].iloc[0])
            c_prox_base = safe_float(prox_luz['100'].iloc[0])
            fu_prox_base = safe_float(prox_luz['Fundos'].iloc[0])

        linha_dia_luz = df_luz[df_luz['Data'] == data_str]
        if not linha_dia_luz.empty:
            try:
                f_def = round(safe_float(linha_dia_luz['Frente'].iloc[0]) % 100, 2)
                c_def = round(safe_float(linha_dia_luz['100'].iloc[0]) % 100, 2)
                fu_def = round(safe_float(linha_dia_luz['Fundos'].iloc[0]) % 100, 2)
            except Exception:
                pass

    if not df_agua.empty and 'Data' in df_agua.columns:
        df_temp_agua = df_agua.copy()
        df_temp_agua['Data_Real'] = pd.to_datetime(df_temp_agua['Data'], format='%d/%m/%Y', errors='coerce')
        data_atual_dt = pd.to_datetime(data_str, format='%d/%m/%Y', errors='coerce')
        ant_agua = df_temp_agua[df_temp_agua['Data_Real'] < data_atual_dt].sort_values('Data_Real')
        if not ant_agua.empty:
            a_ant_base = safe_float(ant_agua['Agua'].iloc[-1])

        prox_agua = df_temp_agua[df_temp_agua['Data_Real'] > data_atual_dt].sort_values('Data_Real')
        if not prox_agua.empty:
            a_prox_base = safe_float(prox_agua['Agua'].iloc[0])

        linha_dia_agua = df_agua[df_agua['Data'] == data_str]
        if not linha_dia_agua.empty:
            try:
                a_def = round(safe_float(linha_dia_agua['Agua'].iloc[0]) % 100, 3)
            except Exception:
                pass

    txt_ant_f = f" (Anterior: {f_ant_base % 100:05.2f})" if tem_hist_luz else ""
    txt_ant_c = f" (Anterior: {c_ant_base % 100:05.2f})" if tem_hist_luz else ""
    txt_ant_fu = f" (Anterior: {fu_ant_base % 100:05.2f})" if tem_hist_luz else ""
    txt_ant_a = f" (Anterior: {a_ant_base % 100:06.3f})" if tem_hist_agua else ""

    with st.form("form_leituras", clear_on_submit=False):
        st.markdown('<h3>Entradas:</h3>', unsafe_allow_html=True)
        st.caption("Luz: digite dezena, unidade e 2 decimais (ex: 25.03)")
        
        st.markdown(f'Frente <span style="color:#778DA9;">- UC 3.960.531.059-96{txt_ant_f}</span>', unsafe_allow_html=True)
        frente_val = st.number_input("Frente", min_value=0.0, format="%.2f", step=0.5, label_visibility="collapsed", value=f_def, key=f"f_{data_str}")
        
        st.markdown(f'100 <span style="color:#778DA9;">- UC 1.804.326.059-23{txt_ant_c}</span>', unsafe_allow_html=True)
        cem_val = st.number_input("100", min_value=0.0, format="%.2f", step=0.5, label_visibility="collapsed", value=c_def, key=f"c_{data_str}")
        
        st.markdown(f'Fundos <span style="color:#778DA9;">- UC 3.977.895.059-66{txt_ant_fu}</span>', unsafe_allow_html=True)
        fundos_val = st.number_input("Fundos", min_value=0.0, format="%.2f", step=0.5, label_visibility="collapsed", value=fu_def, key=f"fu_{data_str}")
        
        st.caption("Água: digite dezena, unidade e 3 decimais (ex: 13.011)")
        st.markdown(f'Água <span style="color:#778DA9;">{txt_ant_a}</span>', unsafe_allow_html=True)
        agua_input = st.number_input("Água", min_value=0.0, format="%.3f", step=0.001, label_visibility="collapsed", value=a_def, key=f"a_{data_str}")

        submitted = st.form_submit_button("Salvar Inteligente", use_container_width=True)

    if submitted:
        if None in [frente_val, cem_val, fundos_val, agua_input]:
            st.warning("⚠️ Por favor, preencha todos os campos antes de salvar.")
        else:
            try:
                f_abs = calcular_leitura_absoluta(frente_val, f_ant_base, ja_tem_historico=tem_hist_luz)
                c_abs = calcular_leitura_absoluta(cem_val, c_ant_base, ja_tem_historico=tem_hist_luz)
                fu_abs = calcular_leitura_absoluta(fundos_val, fu_ant_base, ja_tem_historico=tem_hist_luz)
                a_abs = calcular_leitura_absoluta(agua_input, a_ant_base, ja_tem_historico=tem_hist_agua)
                
                # Se a data editada for a Linha 2 (abertura do ciclo), salva como inteiro
                eh_linha_abertura_luz = (not df_luz.empty and df_luz['Data'].iloc[0] == data_str)
                eh_linha_abertura_agua = (not df_agua.empty and df_agua['Data'].iloc[0] == data_str)
                linha_luz = [
                    data_str, 
                    formatar_para_planilha(f_abs, inteiro=eh_linha_abertura_luz), 
                    formatar_para_planilha(c_abs, inteiro=eh_linha_abertura_luz), 
                    formatar_para_planilha(fu_abs, inteiro=eh_linha_abertura_luz)
                ]
                linha_agua = [
                    data_str,
                    formatar_para_planilha(a_abs, eh_agua=True, inteiro=eh_linha_abertura_agua)
                ]
                
                alertas = []
                salto_f = calcular_consumo_com_virada(f_abs, f_ant_base, casas=2)
                salto_c = calcular_consumo_com_virada(c_abs, c_ant_base, casas=2)
                salto_fu = calcular_consumo_com_virada(fu_abs, fu_ant_base, casas=2)
                salto_a = calcular_consumo_com_virada(a_abs, a_ant_base, casas=3)

                if tem_hist_luz and salto_f > 25.0:
                    alertas.append(f"Frente subiu {salto_f:.1f} kWh ({f_ant_base:.1f} → {f_abs:.1f})")
                if tem_hist_luz and salto_c > 25.0:
                    alertas.append(f"100 subiu {salto_c:.1f} kWh ({c_ant_base:.1f} → {c_abs:.1f})")
                if tem_hist_luz and salto_fu > 25.0:
                    alertas.append(f"Fundos subiu {salto_fu:.1f} kWh ({fu_ant_base:.1f} → {fu_abs:.1f})")
                if tem_hist_agua and salto_a > 5.0:
                    alertas.append(f"Água subiu {salto_a:.3f} m³ ({a_ant_base:.3f} → {a_abs:.3f})")

                # Conferência extra ao inserir data retroativa: verifica se não ficou maior que o dia seguinte já salvo
                if f_prox_base is not None and f_abs > f_prox_base and (f_abs - f_prox_base) < 50000:
                    alertas.append(f"Frente ({f_abs:.1f}) ficou maior que o dia seguinte já salvo ({f_prox_base:.1f})")
                if c_prox_base is not None and c_abs > c_prox_base and (c_abs - c_prox_base) < 50000:
                    alertas.append(f"100 ({c_abs:.1f}) ficou maior que o dia seguinte já salvo ({c_prox_base:.1f})")
                if fu_prox_base is not None and fu_abs > fu_prox_base and (fu_abs - fu_prox_base) < 50000:
                    alertas.append(f"Fundos ({fu_abs:.1f}) ficou maior que o dia seguinte já salvo ({fu_prox_base:.1f})")
                if a_prox_base is not None and a_abs > a_prox_base and (a_abs - a_prox_base) < 50000:
                    alertas.append(f"Água ({a_abs:.3f}) ficou maior que o dia seguinte já salvo ({a_prox_base:.3f})")

                if alertas:
                    st.session_state["msg_alerta"] = "⚠️ Consumo atípico detectado (verifique se houve erro de digitação): " + " | ".join(alertas)

                reord_l = salvar_linha_ordenada(planilha_luz, df_luz, linha_luz, ["Data", "Frente", "100", "Fundos"], "D")
                reord_a = salvar_linha_ordenada(planilha_agua, df_agua, linha_agua, ["Data", "Agua"], "B")

                txt_reord = " — planilha reordenada automaticamente por data!" if (reord_l or reord_a) else ""
                st.session_state["msg_sucesso"] = f"✅ Dados SALVOS para o dia {data_str} (Luz: {mes_ano_luz} | Água: {mes_ano_agua}){txt_reord}"

                # Se acabou de preencher uma data atrasada, já volta o seletor para Hoje automaticamente
                if data_registro != hoje_atual:
                    st.session_state["data_registro_input"] = hoje_atual

                st.rerun()
            except Exception as e:
                st.error(f"⚠️ Erro ao salvar: {e}")

elif menu in ["Frente", "100", "Fundos"]:
    st.markdown(f'<h2 style="margin-bottom: 0px;">⚡ {menu}</h2>', unsafe_allow_html=True)
    st.caption(f"Guia ativa: {mes_ano_luz} Luz ({dias_decorridos_luz}/{dias_totais_luz} dias)")
    
    meta_ideal_diaria = 150.0 / dias_totais_luz if dias_totais_luz > 0 else 5.0
    
    if menu == "Frente":
        c_hoje, p_fech, p_lin, m_ger, m_rec = c_hoje_frente, prev_frente, prev_lin_frente, med_g_frente, med_r_frente
        l_ini, l_atu, v_rs, v_lin_rs, v_res = ini_frente_int, ultima_frente, rs_frente, rs_lin_frente, res_frente
    elif menu == "100":
        c_hoje, p_fech, p_lin, m_ger, m_rec = c_hoje_cem, prev_cem, prev_lin_cem, med_g_cem, med_r_cem
        l_ini, l_atu, v_rs, v_lin_rs, v_res = ini_cem_int, ultima_cem, rs_cem, rs_lin_cem, res_cem
    else:
        c_hoje, p_fech, p_lin, m_ger, m_rec = c_hoje_fundos, prev_fundos, prev_lin_fundos, med_g_fundos, med_r_fundos
        l_ini, l_atu, v_rs, v_lin_rs, v_res = ini_fundos_int, ultima_fundos, rs_fundos, rs_lin_fundos, res_fundos
        
    variacao_ideal = c_hoje - meta_ideal_diaria
    delta_str = f"{variacao_ideal:+.1f} kWh" if abs(variacao_ideal) > 0.01 else "0.0 kWh"

    col1, col2 = st.columns(2)
    with col1:
        st.metric("Consumo Hoje", f"{c_hoje:.1f} kWh", delta_str, delta_color="inverse")
        st.metric("Previsão Fechamento", f"{p_fech:.1f} kWh (R$ {v_rs:.2f})")
    with col2:
        st.metric("Ideal para o Dia", f"{meta_ideal_diaria:.1f} kWh", " ", delta_color="off") 
        st.metric("Dias Restantes", f"{max(0, dias_totais_luz - dias_decorridos_luz)} dias")

    info_res = f" | 💰 Acúmulo Ant.: **R$ {v_res:.2f}**" if v_res > 0 else ""
    info_abaixo50 = " *(Abaixo de R$ 50,00: se fechar assim, acumula p/ próx. ciclo)*" if 0 < v_rs < 50.0 else ""
    st.caption(
        f"🔢 Leitura: Início **{l_ini}** → Atual **{l_atu:.1f}** (Fechamento Inteiro: **{truncar_inteiro(l_atu)}**) | "
        f"📈 Média Ciclo: **{m_ger:.2f} kWh/d** | 🔥 Ritmo 4d: **{m_rec:.2f} kWh/d** "
        f"(Linear: {p_lin:.1f} kWh / R$ {v_lin_rs:.2f}){info_res}{info_abaixo50}"
    )

elif menu == "Água":
    st.markdown('<h2 style="margin-bottom: 0px;">💧 Água</h2>', unsafe_allow_html=True)
    st.caption(f"Guia ativa: {mes_ano_agua} Agua ({dias_decorridos_agua}/{dias_totais_agua} dias)")
    st.metric("Leitura", f"{ultima_agua:.3f} m³")
    
    meta_maxima_agua = 15.0
    saldo_meta = arredondar_excel(meta_maxima_agua - c_ciclo_agua, 3)
    variacao_projecao = arredondar_excel(prev_agua - meta_maxima_agua, 3)
    delta_agua_str = f"{variacao_projecao:+.3f} m³" if abs(variacao_projecao) > 0.001 else "0.000 m³"

    c1, c2 = st.columns(2)
    with c1:
        st.metric("Consumo no Ciclo", f"{c_ciclo_agua:.3f} m³", " ", delta_color="off")
        st.metric("Disponível na Meta", f"{saldo_meta:.3f} m³")
    with c2:
        st.metric("Projeção do Ciclo", f"{prev_agua:.3f} m³", delta_agua_str, delta_color="inverse")
        st.metric("Meta Máxima", f"{meta_maxima_agua:.3f} m³")

    teto_hidrometro = int((ini_agua_int + int(meta_maxima_agua)) % int(LIMITE_RELOGIO))
    st.caption(
        f"🔢 Leitura: Início **{ini_agua_int} m³** → Atual **{ultima_agua:.3f} m³** "
        f"(Fechamento Inteiro: **{truncar_inteiro(ultima_agua)} m³** | Teto Meta: **{teto_hidrometro} m³**) | "
        f"💧 Consumo Última Leitura: **{c_hoje_agua:.3f} m³**"
    )

elif menu == "Resumo dos Ciclos":
    st.markdown('<h2 style="margin-bottom: 0px;">📊 Resumo dos Ciclos</h2>', unsafe_allow_html=True)
    
    ciclos_encontrados = set()
    if mes_ano_luz:
        ciclos_encontrados.add(mes_ano_luz)
    if mes_ano_agua:
        ciclos_encontrados.add(mes_ano_agua)
    for k in config_dict.keys():
        if k.startswith("hist_"):
            partes = k.split("_")
            if len(partes) >= 3:
                ciclos_encontrados.add(partes[1])
    try:
        sp_atual = get_spreadsheet_por_ano(ano_luz)
        for ws in sp_atual.worksheets():
            if ws.title.endswith(" Luz"):
                ciclos_encontrados.add(ws.title.replace(" Luz", "").strip())
    except Exception:
        pass

    def chave_ordenacao_ciclo(c_str):
        try:
            return datetime.strptime(c_str, "%m %Y")
        except Exception:
            return datetime.min

    lista_ciclos = sorted(list(ciclos_encontrados), key=chave_ordenacao_ciclo, reverse=True)
    opcoes_seletor = ["Ciclo Atual (Ativo)"] + [f"Histórico: {c}" for c in lista_ciclos]
    escolha_ciclo = st.selectbox("Consultar Período:", opcoes_seletor, index=0)

    if escolha_ciclo == "Ciclo Atual (Ativo)":
        st.caption(
            f"⚡ Luz ({mes_ano_luz}): {luz_ini_cfg} a {luz_fim_cfg} ({dias_decorridos_luz}/{dias_totais_luz} dias) | "
            f"💧 Água ({mes_ano_agua}): {agua_ini_cfg} a {agua_fim_cfg} ({dias_decorridos_agua}/{dias_totais_agua} dias)"
        )
        tag_f = " *" if 0 < rs_frente < 50.0 else ""
        tag_c = " *" if 0 < rs_cem < 50.0 else ""
        tag_fu = " *" if 0 < rs_fundos < 50.0 else ""
        st.markdown(f"""
        | Medidor | Consumo Atual | Previsão | Prev. R$ |
        | :--- | :--- | :--- | :--- |
        | **Frente** | {c_ciclo_frente:.1f} kWh | {prev_frente:.1f} kWh | R$ {rs_frente:.2f}{tag_f} |
        | **100** | {c_ciclo_cem:.1f} kWh | {prev_cem:.1f} kWh | R$ {rs_cem:.2f}{tag_c} |
        | **Fundos** | {c_ciclo_fundos:.1f} kWh | {prev_fundos:.1f} kWh | R$ {rs_fundos:.2f}{tag_fu} |
        | **100 + Fundos** | **{c_ciclo_cem + c_ciclo_fundos:.1f} kWh** | **{prev_cem + prev_fundos:.1f} kWh** | **R$ {rs_cem + rs_fundos:.2f}** |
        | **Água** | {c_ciclo_agua:.3f} m³ | {prev_agua:.3f} m³ | - |
        """)
        nota_acumulo = ""
        if (res_frente + res_cem + res_fundos) > 0:
            nota_acumulo = f" | 💰 *Inclui resíduo acumulado do ciclo anterior (Frente: R$ {res_frente:.2f}, 100: R$ {res_cem:.2f}, Fundos: R$ {res_fundos:.2f}).*"
        st.caption(
            f"💡 *Previsão Calibrada (75% últimos 4 dias + 25% média acumulada). "
            f"Ref. Linear pura: Frente {prev_lin_frente:.1f} kWh (R$ {rs_lin_frente:.2f}) | "
            f"100+Fundos {prev_lin_cem + prev_lin_fundos:.1f} kWh (R$ {rs_lin_cem + rs_lin_fundos:.2f}). "
            f"Valores individuais marcados com (*) estão abaixo de R$ 50,00 (se fecharem assim, acumulam para o próximo ciclo).* {nota_acumulo}"
        )
    else:
        ciclo_sel = escolha_ciclo.replace("Histórico: ", "").strip()
        ano_sel = ciclo_sel.split(" ")[-1] if " " in ciclo_sel else agora_br().strftime("%Y")
        
        h_luz_ini = obter_cfg_ciclo(config_dict, ciclo_sel, 'luz_inicio', luz_ini_cfg, usar_ativo=False)
        h_luz_fim = obter_cfg_ciclo(config_dict, ciclo_sel, 'luz_fim', luz_fim_cfg, usar_ativo=False)
        h_agua_ini = obter_cfg_ciclo(config_dict, ciclo_sel, 'agua_inicio', agua_ini_cfg, usar_ativo=False)
        h_agua_fim = obter_cfg_ciclo(config_dict, ciclo_sel, 'agua_fim', agua_fim_cfg, usar_ativo=False)

        hc_f = hc_c = hc_fu = hc_a = hc_a_int = 0.0
        h_ult_luz = None
        h_ult_agua = None
        df_hl = pd.DataFrame()
        try:
            aba_h_luz = obter_aba_luz(ciclo_sel, ano_sel)
            vals_hl = aba_h_luz.get_values()
            if len(vals_hl) > 1:
                df_hl = pd.DataFrame(vals_hl[1:], columns=vals_hl[0])
                df_hl, _ = ordenar_df_por_data(df_hl)
                hc_f = calcular_consumo_com_virada(truncar_inteiro(df_hl['Frente'].iloc[-1]), truncar_inteiro(df_hl['Frente'].iloc[0]), casas=0)
                hc_c = calcular_consumo_com_virada(truncar_inteiro(df_hl['100'].iloc[-1]), truncar_inteiro(df_hl['100'].iloc[0]), casas=0)
                hc_fu = calcular_consumo_com_virada(truncar_inteiro(df_hl['Fundos'].iloc[-1]), truncar_inteiro(df_hl['Fundos'].iloc[0]), casas=0)
                if len(df_hl) >= 2 and 'Data' in df_hl.columns:
                    h_ult_luz = df_hl['Data'].iloc[-1]
        except Exception:
            pass

        try:
            aba_h_agua = obter_aba_agua(ciclo_sel, ano_sel)
            vals_ha = aba_h_agua.get_values()
            if len(vals_ha) > 1:
                df_ha = pd.DataFrame(vals_ha[1:], columns=vals_ha[0])
                df_ha, _ = ordenar_df_por_data(df_ha)
                ini_ha_int = truncar_inteiro(df_ha['Agua'].iloc[0])
                ult_ha_real = safe_float(df_ha['Agua'].iloc[-1])
                ult_ha_int = truncar_inteiro(ult_ha_real)
                hc_a = calcular_consumo_com_virada(ult_ha_real, ini_ha_int, casas=3)
                hc_a_int = calcular_consumo_com_virada(ult_ha_int, ini_ha_int, casas=0)
                if len(df_ha) >= 2 and 'Data' in df_ha.columns:
                    h_ult_agua = df_ha['Data'].iloc[-1]
        except Exception:
            pass

        h_dias_tot_luz, h_dias_dec_luz = calcular_dias(h_luz_ini, h_luz_fim, h_ult_luz)
        h_dias_tot_agua, h_dias_dec_agua = calcular_dias(h_agua_ini, h_agua_fim, h_ult_agua)

        h_kwh_f = safe_float(obter_cfg_ciclo(config_dict, ciclo_sel, 'luz_kwh_frente', kwh_frente, usar_ativo=False))
        h_kwh_c = safe_float(obter_cfg_ciclo(config_dict, ciclo_sel, 'luz_kwh_cem', kwh_cem, usar_ativo=False))
        h_kwh_fu = safe_float(obter_cfg_ciclo(config_dict, ciclo_sel, 'luz_kwh_fundos', kwh_fundos, usar_ativo=False))

        h_taxas = arredondar_excel(
            safe_float(obter_cfg_ciclo(config_dict, ciclo_sel, 'luz_pis', 0.0, usar_ativo=False)) +
            safe_float(obter_cfg_ciclo(config_dict, ciclo_sel, 'luz_icms', 0.0, usar_ativo=False)) +
            safe_float(obter_cfg_ciclo(config_dict, ciclo_sel, 'luz_ilum', 0.0, usar_ativo=False)) +
            safe_float(obter_cfg_ciclo(config_dict, ciclo_sel, 'luz_outros', 0.0, usar_ativo=False)),
            2
        )

        h_res_f = safe_float(obter_cfg_ciclo(config_dict, ciclo_sel, 'luz_res_frente', 0.0, usar_ativo=False))
        h_res_c = safe_float(obter_cfg_ciclo(config_dict, ciclo_sel, 'luz_res_cem', 0.0, usar_ativo=False))
        h_res_fu = safe_float(obter_cfg_ciclo(config_dict, ciclo_sel, 'luz_res_fundos', 0.0, usar_ativo=False))

        h_ap_f = str(obter_cfg_ciclo(config_dict, ciclo_sel, 'luz_aplica_frente', 'True', usar_ativo=False)).upper() == 'TRUE'
        h_ap_c = str(obter_cfg_ciclo(config_dict, ciclo_sel, 'luz_aplica_cem', 'True', usar_ativo=False)).upper() == 'TRUE'
        h_ap_fu = str(obter_cfg_ciclo(config_dict, ciclo_sel, 'luz_aplica_fundos', 'False', usar_ativo=False)).upper() == 'TRUE'

        h_soc_f = str(obter_cfg_ciclo(config_dict, ciclo_sel, 'luz_soc_frente', 'True', usar_ativo=False)).upper() == 'TRUE'
        h_soc_c = str(obter_cfg_ciclo(config_dict, ciclo_sel, 'luz_soc_cem', 'True', usar_ativo=False)).upper() == 'TRUE'
        h_soc_fu = str(obter_cfg_ciclo(config_dict, ciclo_sel, 'luz_soc_fundos', 'False', usar_ativo=False)).upper() == 'TRUE'

        hp_f, _, _, _ = calcular_projecao_luz_inteligente(df_hl, 'Frente', h_dias_tot_luz, h_dias_dec_luz)
        hp_c, _, _, _ = calcular_projecao_luz_inteligente(df_hl, '100', h_dias_tot_luz, h_dias_dec_luz)
        hp_fu, _, _, _ = calcular_projecao_luz_inteligente(df_hl, 'Fundos', h_dias_tot_luz, h_dias_dec_luz)
        hp_a = hc_a_int if h_dias_dec_agua >= h_dias_tot_agua else (arredondar_excel((hc_a / h_dias_dec_agua) * h_dias_tot_agua, 3) if h_dias_dec_agua > 0 else 0.0)

        hrs_f = calcular_valor_fatura(hp_f, h_kwh_f, h_taxas, h_ap_f, h_soc_f, h_res_f)
        hrs_c = calcular_valor_fatura(hp_c, h_kwh_c, h_taxas, h_ap_c, h_soc_c, h_res_c)
        hrs_fu = calcular_valor_fatura(hp_fu, h_kwh_fu, h_taxas, h_ap_fu, h_soc_fu, h_res_fu)

        st.caption(
            f"🏛️ Cofre Histórico ({ciclo_sel}) — ⚡ Luz: {h_luz_ini} a {h_luz_fim} (Taxas Subvenção+Ilum: R$ {h_taxas:.2f}) | "
            f"💧 Água: {h_agua_ini} a {h_agua_fim}"
        )
        htag_f = " (Acumulou p/ próx.)" if 0 < hrs_f < 50.0 else ""
        htag_c = " (Acumulou p/ próx.)" if 0 < hrs_c < 50.0 else ""
        htag_fu = " (Acumulou p/ próx.)" if 0 < hrs_fu < 50.0 else ""
        st.markdown(f"""
        | Medidor | Consumo Inteiro | Fechamento / Prev. | Valor R$ (Tarifa da Época) |
        | :--- | :--- | :--- | :--- |
        | **Frente** | {hc_f:.0f} kWh | {hp_f:.0f} kWh | R$ {hrs_f:.2f}{htag_f} |
        | **100** | {hc_c:.0f} kWh | {hp_c:.0f} kWh | R$ {hrs_c:.2f}{htag_c} |
        | **Fundos** | {hc_fu:.0f} kWh | {hp_fu:.0f} kWh | R$ {hrs_fu:.2f}{htag_fu} |
        | **100 + Fundos** | **{hc_c + hc_fu:.0f} kWh** | **{hp_c + hp_fu:.0f} kWh** | **R$ {hrs_c + hrs_fu:.2f}** |
        | **Água** | {hc_a_int:.0f} m³ *(Lido: {hc_a:.3f})* | {hp_a:.0f} m³ | - |
        """)

elif menu == "Configuração de Ciclo":
    st.markdown('<h2 style="margin-bottom: 0px;">⚙️ Configuração do Mês</h2>', unsafe_allow_html=True)
    
    if "msg_cfg" in st.session_state:
        st.success(st.session_state.pop("msg_cfg"))

    aba_luz, aba_agua = st.tabs(["⚡ Luz", "💧 Água"])
    
    with aba_luz:
        with st.form("form_config_luz"):
            st.subheader(f"Período do Ciclo (Guia Ativa: {mes_ano_luz} Luz)")
            c1, c2 = st.columns(2)
            with c1:
                try:
                    val_ini_luz = datetime.strptime(config_dict.get('luz_inicio', ''), "%d/%m/%Y").date()
                except Exception:
                    val_ini_luz = None
                inicio_luz = st.date_input("Leitura Anterior (Início)", value=val_ini_luz, format="DD/MM/YYYY")
            with c2:
                try:
                    val_fim_luz = datetime.strptime(config_dict.get('luz_fim', ''), "%d/%m/%Y").date()
                except Exception:
                    val_fim_luz = None
                fim_luz = st.date_input("Próxima Leitura (Fim)", value=val_fim_luz, format="DD/MM/YYYY")
                
            st.subheader("Taxas Fixas da Fatura (R$)")
            st.caption("Valores da coluna 'Valor (R$)' da conta (Subvenção Baixa Renda + Ilum. Pública):")
            t1, t2 = st.columns(2)
            with t1:
                pis_luz = st.number_input("PIS/COFINS da Subvenção", value=safe_float(config_dict.get('luz_pis', 0.0)), format="%.2f", step=0.10)
                icms_luz = st.number_input("ICMS da Subvenção", value=safe_float(config_dict.get('luz_icms', 0.0)), format="%.2f", step=0.10)
            with t2:
                ilum_luz = st.number_input("Contrib. Ilum. Pública", value=safe_float(config_dict.get('luz_ilum', 0.0)), format="%.2f", step=0.10)
                outras_luz = st.number_input("Outros / Bandeira Extra", value=safe_float(config_dict.get('luz_outros', 0.0)), format="%.2f", step=0.10)
                
            st.subheader("Preço Unit. (R$) com Tributos (kWh)")
            k1, k2, k3 = st.columns(3)
            with k1:
                k_frente = st.number_input("Frente (R$)", value=safe_float(config_dict.get('luz_kwh_frente', 0.0)), format="%.5f", step=0.01)
            with k2:
                k_cem = st.number_input("100 (R$)", value=safe_float(config_dict.get('luz_kwh_cem', 0.0)), format="%.5f", step=0.01)
            with k3:
                k_fundos = st.number_input("Fundos (R$)", value=safe_float(config_dict.get('luz_kwh_fundos', 0.0)), format="%.5f", step=0.01)
            
            st.write("Aplicar taxas fixas (Subvenção + Ilum.) a quais medidores?")
            col_a, col_b, col_c = st.columns(3)
            with col_a:
                t_frente = st.checkbox("Frente", value=aplica_frente)
            with col_b:
                t_cem = st.checkbox("100", value=aplica_cem)
            with col_c:
                t_fundos = st.checkbox("Fundos", value=aplica_fundos)
                
            st.write("Aplicar Tarifa Social (Isenção de 80kWh)?")
            col_sa, col_sb, col_sc = st.columns(3)
            with col_sa:
                s_frente = st.checkbox("Frente (Social)", value=soc_frente)
            with col_sb:
                s_cem = st.checkbox("100 (Social)", value=soc_cem)
            with col_sc:
                s_fundos = st.checkbox("Fundos (Social)", value=soc_fundos)

            with st.expander("💰 Resíduo Acumulado (< R$ 50,00 vindo do ciclo anterior)"):
                st.caption("Se uma conta fechou abaixo de R$ 50,00 no ciclo passado, o valor é repassado automaticamente para cá ao abrir o novo ciclo:")
                cr1, cr2, cr3 = st.columns(3)
                with cr1:
                    r_frente_in = st.number_input("Resíduo Frente (R$)", value=float(res_frente), format="%.2f", step=1.0)
                with cr2:
                    r_cem_in = st.number_input("Resíduo 100 (R$)", value=float(res_cem), format="%.2f", step=1.0)
                with cr3:
                    r_fundos_in = st.number_input("Resíduo Fundos (R$)", value=float(res_fundos), format="%.2f", step=1.0)
                
            submit_luz = st.form_submit_button("Salvar Ciclo da Luz", use_container_width=True)
            
            if submit_luz:
                try:
                    novo_ini_str = inicio_luz.strftime("%d/%m/%Y") if inicio_luz else ""
                    novo_fim_str = fim_luz.strftime("%d/%m/%Y") if fim_luz else ""
                    novo_mes_ano, novo_ano = extrair_mes_ano_ciclo(novo_fim_str)
                    
                    # Se estiver abrindo um NOVO ciclo (mudou o mês/ano), verifica se o ciclo que está fechando
                    # ficou abaixo de R$ 50,00 em algum medidor para repassar o acúmulo automaticamente!
                    novo_res_f = float(r_frente_in)
                    novo_res_c = float(r_cem_in)
                    novo_res_fu = float(r_fundos_in)
                    if novo_mes_ano != mes_ano_luz:
                        novo_res_f = float(rs_frente) if (0.0 < rs_frente < 50.0) else 0.0
                        novo_res_c = float(rs_cem) if (0.0 < rs_cem < 50.0) else 0.0
                        novo_res_fu = float(rs_fundos) if (0.0 < rs_fundos < 50.0) else 0.0

                    nova_aba_luz = obter_aba_luz(novo_mes_ano, novo_ano)
                    vals_nova_aba = nova_aba_luz.get_values()
                    if len(vals_nova_aba) <= 1 and not df_luz.empty:
                        linha_base = df_luz[df_luz['Data'] == novo_ini_str]
                        if not linha_base.empty:
                            r_base = linha_base.iloc[-1]
                        else:
                            r_base = df_luz.iloc[-1]
                        data_linha2 = novo_ini_str if novo_ini_str else r_base['Data']
                        # Abre o novo ciclo sempre com leitura INTEIRA (a fração vai para o próximo ciclo)
                        nova_aba_luz.append_row([
                            data_linha2,
                            formatar_para_planilha(safe_float(r_base['Frente']), inteiro=True),
                            formatar_para_planilha(safe_float(r_base['100']), inteiro=True),
                            formatar_para_planilha(safe_float(r_base['Fundos']), inteiro=True)
                        ], value_input_option="USER_ENTERED")

                    p_hist = f"hist_{novo_mes_ano}_"
                    update_configs({
                        "luz_inicio": novo_ini_str,
                        "luz_fim": novo_fim_str,
                        "luz_pis": float(pis_luz), "luz_icms": float(icms_luz),
                        "luz_ilum": float(ilum_luz), "luz_outros": float(outras_luz),
                        "luz_kwh_frente": float(k_frente), "luz_kwh_cem": float(k_cem), "luz_kwh_fundos": float(k_fundos),
                        "luz_aplica_frente": bool(t_frente), "luz_aplica_cem": bool(t_cem), "luz_aplica_fundos": bool(t_fundos),
                        "luz_soc_frente": bool(s_frente), "luz_soc_cem": bool(s_cem), "luz_soc_fundos": bool(s_fundos),
                        "luz_res_frente": novo_res_f, "luz_res_cem": novo_res_c, "luz_res_fundos": novo_res_fu,
                        f"{p_hist}luz_inicio": novo_ini_str,
                        f"{p_hist}luz_fim": novo_fim_str,
                        f"{p_hist}luz_pis": float(pis_luz), f"{p_hist}luz_icms": float(icms_luz),
                        f"{p_hist}luz_ilum": float(ilum_luz), f"{p_hist}luz_outros": float(outras_luz),
                        f"{p_hist}luz_kwh_frente": float(k_frente), f"{p_hist}luz_kwh_cem": float(k_cem), f"{p_hist}luz_kwh_fundos": float(k_fundos),
                        f"{p_hist}luz_aplica_frente": bool(t_frente), f"{p_hist}luz_aplica_cem": bool(t_cem), f"{p_hist}luz_aplica_fundos": bool(t_fundos),
                        f"{p_hist}luz_soc_frente": bool(s_frente), f"{p_hist}luz_soc_cem": bool(s_cem), f"{p_hist}luz_soc_fundos": bool(s_fundos),
                        f"{p_hist}luz_res_frente": novo_res_f, f"{p_hist}luz_res_cem": novo_res_c, f"{p_hist}luz_res_fundos": novo_res_fu
                    })
                    st.session_state["msg_cfg"] = f"✅ Ciclo da Luz salvo e arquivado no Cofre Histórico ({novo_mes_ano})!"
                    st.rerun()
                except Exception as e:
                    st.error(f"⚠️ Erro ao salvar configs: {e}")

        if not df_luz.empty:
            with st.expander("🔢 Conferir / Ajustar Leituras Iniciais Inteiras da Conta (Linha 2)"):
                st.caption(f"Leitura inicial inteira gravada na Linha 2 da guia **{mes_ano_luz} Luz** (Data: {df_luz['Data'].iloc[0]}):")
                with st.form("form_ajuste_linha2_luz"):
                    ca1, ca2, ca3 = st.columns(3)
                    with ca1:
                        l2_f = st.number_input("Frente Inicial", value=int(ini_frente_int), step=1)
                    with ca2:
                        l2_c = st.number_input("100 Inicial", value=int(ini_cem_int), step=1)
                    with ca3:
                        l2_fu = st.number_input("Fundos Inicial", value=int(ini_fundos_int), step=1)
                    if st.form_submit_button("Atualizar Linha 2 (Inteira)", use_container_width=True):
                        try:
                            dt_l2 = df_luz['Data'].iloc[0]
                            planilha_luz.update(
                                values=[[dt_l2, str(int(l2_f)), str(int(l2_c)), str(int(l2_fu))]],
                                range_name="A2:D2",
                                value_input_option="USER_ENTERED"
                            )
                            st.session_state["msg_cfg"] = f"✅ Leituras iniciais inteiras atualizadas na guia {mes_ano_luz} Luz!"
                            st.rerun()
                        except Exception as e:
                            st.error(f"⚠️ Erro ao atualizar Linha 2: {e}")

    with aba_agua:
        with st.form("form_config_agua"):
            st.subheader(f"Período do Ciclo (Guia Ativa: {mes_ano_agua} Agua)")
            c1, c2 = st.columns(2)
            with c1:
                try:
                    val_ini_agua = datetime.strptime(config_dict.get('agua_inicio', ''), "%d/%m/%Y").date()
                except Exception:
                    val_ini_agua = None
                inicio_agua = st.date_input("Início do Ciclo", value=val_ini_agua, format="DD/MM/YYYY", key="inicio_agua")
            with c2:
                try:
                    val_fim_agua = datetime.strptime(config_dict.get('agua_fim', ''), "%d/%m/%Y").date()
                except Exception:
                    val_fim_agua = None
                fim_agua = st.date_input("Fim do Ciclo", value=val_fim_agua, format="DD/MM/YYYY", key="fim_agua")
            
            submit_agua = st.form_submit_button("Salvar Ciclo da Água", use_container_width=True)
            if submit_agua:
                try:
                    novo_ini_a_str = inicio_agua.strftime("%d/%m/%Y") if inicio_agua else ""
                    novo_fim_a_str = fim_agua.strftime("%d/%m/%Y") if fim_agua else ""
                    novo_mes_ano_a, novo_ano_a = extrair_mes_ano_ciclo(novo_fim_a_str)
                    
                    nova_aba_agua = obter_aba_agua(novo_mes_ano_a, novo_ano_a)
                    vals_nova_agua = nova_aba_agua.get_values()
                    if len(vals_nova_agua) <= 1 and not df_agua.empty:
                        linha_base_a = df_agua[df_agua['Data'] == novo_ini_a_str]
                        if not linha_base_a.empty:
                            r_base_a = linha_base_a.iloc[-1]
                        else:
                            r_base_a = df_agua.iloc[-1]
                        data_linha2_a = novo_ini_a_str if novo_ini_a_str else r_base_a['Data']
                        # Abre o novo ciclo da Água sempre em número INTEIRO (os litros/milésimos vão para o próximo ciclo)
                        nova_aba_agua.append_row([
                            data_linha2_a,
                            formatar_para_planilha(safe_float(r_base_a['Agua']), eh_agua=True, inteiro=True)
                        ], value_input_option="USER_ENTERED")

                    p_hist_a = f"hist_{novo_mes_ano_a}_"
                    update_configs({
                        "agua_inicio": novo_ini_a_str,
                        "agua_fim": novo_fim_a_str,
                        f"{p_hist_a}agua_inicio": novo_ini_a_str,
                        f"{p_hist_a}agua_fim": novo_fim_a_str
                    })
                    st.session_state["msg_cfg"] = f"✅ Ciclo da Água salvo e arquivado no Cofre Histórico ({novo_mes_ano_a})!"
                    st.rerun()
                except Exception as e:
                    st.error(f"⚠️ Erro ao salvar configs: {e}")

        if not df_agua.empty:
            with st.expander("🔢 Conferir / Ajustar Leitura Inicial Inteira da Água (Linha 2)"):
                st.caption(f"Leitura inicial inteira gravada na Linha 2 da guia **{mes_ano_agua} Agua** (Data: {df_agua['Data'].iloc[0]}):")
                with st.form("form_ajuste_linha2_agua"):
                    l2_a = st.number_input("Água Inicial Inteira (m³)", value=int(ini_agua_int), step=1)
                    if st.form_submit_button("Atualizar Linha 2 da Água (Inteira)", use_container_width=True):
                        try:
                            dt_l2_a = df_agua['Data'].iloc[0]
                            planilha_agua.update(
                                values=[[dt_l2_a, str(int(l2_a))]],
                                range_name="A2:B2",
                                value_input_option="USER_ENTERED"
                            )
                            st.session_state["msg_cfg"] = f"✅ Leitura inicial inteira atualizada na guia {mes_ano_agua} Agua!"
                            st.rerun()
                        except Exception as e:
                            st.error(f"⚠️ Erro ao atualizar Linha 2 da Água: {e}")
# === FIM DO CÓDIGO - VERSÃO 1.22 ===
