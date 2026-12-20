import tkinter as tk
from tkinter import filedialog, messagebox
import threading
import sys
import os
import logging
import traceback
import platform
import subprocess
import re
from pathlib import Path

__version__ = "4.7.5"

# --- VARIÁVEIS GLOBAIS PARA LAZY LOADING ---
pd = None
Workbook = None
Font = PatternFill = Alignment = Border = Side = None

def preload_heavy_libs():
    global pd, Workbook, Font, PatternFill, Alignment, Border, Side
    if pd is None:
        try:
            import pandas as pd
            from openpyxl import Workbook
            from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
            logging.info("Bibliotecas pesadas carregadas em background com sucesso.")
        except Exception as e:
            logging.error(f"Erro no pre-load: {e}")

# --- 1. CONFIGURAÇÕES BASE ---
if getattr(sys, 'frozen', False):
    PASTA_APP = Path(sys.executable).parent
    PASTA_TEMP = Path(sys._MEIPASS) if hasattr(sys, '_MEIPASS') else PASTA_APP
else:
    PASTA_APP = Path(__file__).parent
    PASTA_TEMP = PASTA_APP

# Pasta de tabelas no perfil do usuário (evita bloqueio de Administrador em C:\Program Files no Windows)
PASTA_TABELAS_BUNDLE = PASTA_APP / 'Tabelas_Oficiais'
PASTA_TABELAS = Path.home() / '.nash_tabelas' if getattr(sys, 'frozen', False) else PASTA_TABELAS_BUNDLE
PASTA_TABELAS.mkdir(parents=True, exist_ok=True)

ARQUIVO_TJMG = PASTA_TABELAS / 'tabela_tjmg.xlsx'
ARQUIVO_CACHE_BCB = PASTA_TABELAS / 'cache_bcb.csv'
URL_RAW_TJMG = "https://raw.githubusercontent.com/dgwelsongoncalves-netizen/Calculos-juridicos/main/Tabelas_Oficiais/tabela_tjmg.xlsx"

# Se estiver rodando instalado no Windows e a pasta do usuário ainda não tiver as tabelas base, copia do instalador
if PASTA_TABELAS != PASTA_TABELAS_BUNDLE:
    import shutil
    for _arq in ('tabela_tjmg.xlsx', 'cache_bcb.csv'):
        _orig = PASTA_TABELAS_BUNDLE / _arq
        _dest = PASTA_TABELAS / _arq
        if _orig.exists() and not _dest.exists():
            try: shutil.copy2(_orig, _dest)
            except Exception: pass

ARQUIVO_LOG = (Path.home() if getattr(sys, 'frozen', False) else PASTA_APP) / "nash_system.log"
logging.basicConfig(filename=ARQUIVO_LOG, level=logging.INFO, format="%(asctime)s - %(levelname)s - %(message)s", datefmt="%d/%m/%Y %H:%M:%S", encoding="utf-8")
logging.info(f"--- Nash System v{__version__} Iniciado ---")

# --- 2. CARREGAMENTO E SINCRONIZAÇÃO DE DADOS ---
URL_RAW_TJMG_SHA256 = URL_RAW_TJMG + ".sha256"
# Marca da última consulta ao GitHub: evita baixar a tabela a cada cálculo enquanto o TJMG
# ainda não publicou a do mês (ela sai na segunda quinzena).
ARQUIVO_TJMG_ULTIMA_CONSULTA = PASTA_TABELAS / '.tjmg_ultima_consulta'
INTERVALO_CONSULTA_TJMG_S = 6 * 3600
TIMEOUT_DOWNLOAD_TJMG_S = 6


def _tjmg_precisa_consultar(forcar):
    """Consulta o GitHub se a cópia local não vale para o mês corrente (no máximo a cada 6 h).

    Usa a validade escrita na própria tabela ("Tabela Válida para: <MÊS> DE <ANO>"), e não a
    data do arquivo: assim a tabela publicada na segunda quinzena chega no mesmo mês.
    """
    import tabela_tjmg
    import time
    from datetime import date
    if forcar:
        return True
    validade_local = tabela_tjmg.local_valid_for(ARQUIVO_TJMG)
    if validade_local is None:
        return True  # sem cópia local legível: tenta sempre
    hoje = date.today()
    if validade_local >= (hoje.year, hoje.month):
        return False
    if ARQUIVO_TJMG_ULTIMA_CONSULTA.exists():
        return time.time() - ARQUIVO_TJMG_ULTIMA_CONSULTA.stat().st_mtime >= INTERVALO_CONSULTA_TJMG_S
    return True


def _baixar(url):
    import urllib.request
    req = urllib.request.Request(url, headers={"User-Agent": "NashSystem-TableSync", "Cache-Control": "no-cache"})
    with urllib.request.urlopen(req, timeout=TIMEOUT_DOWNLOAD_TJMG_S) as resp:
        return resp.read()


def sincronizar_tabela_tjmg_github(forcar=False):
    """Baixa a tabela_tjmg.xlsx do GitHub para a máquina local sem precisar reinstalar o .exe.

    Só substitui a cópia local se o arquivo baixado (1) tiver o SHA-256 publicado em
    tabela_tjmg.xlsx.sha256 e (2) passar na validação de tabela_tjmg.accept_download: formato,
    meses em sequência e todos os fatores históricos coerentes com a cópia local pela regra do
    TJMG. Qualquer falha mantém a cópia local e fica registrada no log.
    """
    import tabela_tjmg
    try:
        if not _tjmg_precisa_consultar(forcar):
            return False
        ARQUIVO_TJMG_ULTIMA_CONSULTA.touch()
        conteudo = _baixar(URL_RAW_TJMG)
        hash_publicado = _baixar(URL_RAW_TJMG_SHA256).decode("ascii").split()[0]
        motivo = tabela_tjmg.accept_download(conteudo, hash_publicado, ARQUIVO_TJMG)
        if motivo is None:
            validade = tabela_tjmg.month_name(tabela_tjmg.local_valid_for(ARQUIVO_TJMG))
            logging.info(f"[TJMG] tabela atualizada a partir do GitHub: valida_para={validade} sha256={hash_publicado}")
            return True
        if motivo.startswith("sem novidade"):
            logging.info(f"[TJMG] {motivo}; mantida a cópia local.")
        else:
            logging.warning(f"[TJMG] tabela baixada RECUSADA ({motivo}); mantida a cópia local.")
    except Exception as e:
        logging.warning(f"Não foi possível sincronizar tabela TJMG via GitHub (usando cópia local): {e}")
    return False

def carregar_tjmg():
    preload_heavy_libs()
    sincronizar_tabela_tjmg_github(forcar=False)
    try:
        if not ARQUIVO_TJMG.exists(): raise FileNotFoundError("O arquivo 'tabela_tjmg.xlsx' não foi encontrado na pasta 'Tabelas_Oficiais'.")
        df = pd.read_excel(ARQUIVO_TJMG, sheet_name='Plan1', skiprows=8, names=['ANO', 'MÊS', 'ÍNDICE']).dropna(subset=['MÊS', 'ÍNDICE'])
        meses = {'Janeiro': '01', 'Fevereiro': '02', 'Março': '03', 'Abril': '04', 'Maio': '05', 'Junho': '06', 'Julho': '07', 'Agosto': '08', 'Setembro': '09', 'Outubro': '10', 'Novembro': '11', 'Dezembro': '12'}
        df['MÊS_NUM'] = df['MÊS'].str.strip().map(meses)
        df = df.dropna(subset=['MÊS_NUM'])
        df['DATA_REF'] = pd.to_datetime(df['ANO'].astype(int).astype(str) + '-' + df['MÊS_NUM'] + '-01')
        return df[['DATA_REF', 'ÍNDICE']].set_index('DATA_REF')
    except Exception as e: raise Exception(f"Falha ao carregar tabela do TJMG:\n{e}")

# Séries do BCB que os motores multiplicam ou somam mês a mês desde a data mais antiga do cálculo.
# Um mês ausente numa delas não gera erro: o produto (ou a soma) apenas ignora o mês, ou seja,
# o fator sai como 1,0. Por isso a cobertura delas é conferida antes de qualquer cálculo.
# A TAXA_LEGAL (série 29543) fica de fora: só existe a partir de 08/2024 e os motores não a usam
# (calculam a taxa legal como Selic - IPCA).
SERIES_BCB_COBERTURA_OBRIGATORIA = ('SELIC', 'IPCA', 'IPCA_E', 'POUPANCA')

class CoberturaBCBInsuficienteError(Exception):
    """As taxas do BCB disponíveis não cobrem todo o período do cálculo."""

def _mes_inicial(data):
    return pd.to_datetime(f"{data.year}-{data.month:02d}-01")

def verificar_cobertura_bcb(dados_bcb, data_minima, origem):
    """Confere se cada série obrigatória tem todos os meses desde o mês de `data_minima` até o seu último mês disponível.

    O fim das séries não é exigido porque o IPCA e o IPCA-E saem com defasagem de um ou dois meses,
    e os motores já tratam o mês ainda não publicado. Lança CoberturaBCBInsuficienteError se faltar algum mês.
    """
    if pd.isna(data_minima): return
    inicio = _mes_inicial(data_minima)
    for serie in SERIES_BCB_COBERTURA_OBRIGATORIA:
        meses = dados_bcb[serie].index
        if len(meses) == 0:
            raise CoberturaBCBInsuficienteError(f"{origem}: a série {serie} está vazia (o cálculo precisa dela desde {inicio:%m/%Y}).")
        exigidos = pd.date_range(inicio, meses.max(), freq='MS')  # vazio se a série ainda não chegou ao mês inicial
        faltantes = exigidos.difference(meses)
        if len(faltantes) > 0:
            raise CoberturaBCBInsuficienteError(
                f"{origem}: a série {serie} não tem {len(faltantes)} mês(es) necessário(s) ao cálculo, "
                f"de {faltantes.min():%m/%Y} a {faltantes.max():%m/%Y} (o cálculo precisa dela desde {inicio:%m/%Y}).")

def _ler_cache_bcb():
    df_cache = pd.read_csv(ARQUIVO_CACHE_BCB, index_col=0, parse_dates=True)
    return {s: df_cache[[s]].dropna() for s in ('SELIC', 'IPCA', 'TAXA_LEGAL', 'IPCA_E', 'POUPANCA')}

def _gravar_cache_bcb(df_novo):
    """Mescla as taxas novas no cache local, sem apagar os meses que já estavam lá.

    Antes o cache era sobrescrito só com o período do último cálculo. Um cálculo com datas recentes
    deixava o cache começando, por exemplo, em 10/2024; se a API do BCB falhasse no cálculo seguinte,
    os meses anteriores faltavam e a Selic da fase 1 da R5 saía com fator 1,0, sem nenhum aviso.
    """
    if ARQUIVO_CACHE_BCB.exists():
        try:
            df_antigo = pd.read_csv(ARQUIVO_CACHE_BCB, index_col=0, parse_dates=True)
            df_novo = df_novo.combine_first(df_antigo)  # o dado novo prevalece no mesmo mês
        except Exception as e_leitura:
            logging.warning(f"Cache do BCB ilegível; será regravado só com a consulta atual: {e_leitura}")
    df_novo.sort_index().to_csv(ARQUIVO_CACHE_BCB)

def _indice_so_data_inicial(df_serie, nome_serie):
    """Deixa a série do SGS indexada só pela data inicial do período, com uma única coluna.

    Séries com data final (ex.: poupança, SGS 195, rendimento de cada dia de aniversário até o mês
    seguinte) vêm em formatos diferentes conforme a versão do python-bcb: na 0.4.0, índice 'Date' e
    uma coluna extra 'dataFim'; na 0.5.0, um MultiIndex ('Date', 'enddate'). O MultiIndex quebrava o
    resample('MS') e derrubava toda a consulta à API (o cálculo caía no cache, às vezes incompleto).
    """
    if isinstance(df_serie.index, pd.MultiIndex):
        df_serie = df_serie.copy()
        df_serie.index = pd.DatetimeIndex(df_serie.index.get_level_values(0), name='Date')
    return df_serie[[nome_serie]]

def _datas_finais_alternativas_sgs(hoje):
    """Datas finais tentadas, em ordem: hoje (padrão do python-bcb), fim do mês e fim do ano.

    Todas trazem os mesmos dados (o SGS só devolve o que já foi publicado), mas geram URLs diferentes.
    """
    return [None, hoje + pd.offsets.MonthEnd(0), hoje + pd.offsets.YearEnd(0)]

def _baixar_serie_sgs(sgs, nome_serie, codigo_sgs, inicio):
    """Baixa uma série do SGS e, se falhar, repete a consulta com outra data final.

    Em 16/12/2026 a API do BCB (atrás de uma CDN) passou a responder HTTP 304 sem dados para uma URL
    exata (IPCA, 433, de 01/01/2017 a 16/12/2026), enquanto o mesmo período com um dia a mais ou a
    menos respondia 200. Um 304 espúrio assim derrubava a consulta inteira e jogava o cálculo no cache.
    Mudar a data final muda a URL e contorna a resposta corrompida, sem alterar os dados obtidos.
    """
    hoje = pd.Timestamp.today().normalize()
    erro = None
    for tentativa, data_final in enumerate(_datas_finais_alternativas_sgs(hoje), start=1):
        try:
            if data_final is None:
                df = sgs.get({nome_serie: codigo_sgs}, start=inicio)
            else:
                df = sgs.get({nome_serie: codigo_sgs}, start=inicio, end=data_final.strftime('%Y-%m-%d'))
            if tentativa > 1:
                logging.info(f"[BCB] série {nome_serie} ({codigo_sgs}) obtida na tentativa {tentativa}, "
                             f"com data final {data_final:%d/%m/%Y}.")
            return df
        except Exception as e_serie:
            erro = e_serie
            logging.warning(f"[BCB] série {nome_serie} ({codigo_sgs}) falhou na tentativa {tentativa}: {e_serie}")
    raise erro

def carregar_taxas_bcb(data_minima):
    try:
        from bcb import sgs
        str_data_inicio = '2010-01-01' if pd.isna(data_minima) else f"{data_minima.year}-{data_minima.month:02d}-01"
        df_selic = _baixar_serie_sgs(sgs, 'SELIC', 4390, str_data_inicio).apply(pd.to_numeric, errors='coerce').fillna(0) / 100.0
        df_selic.index = df_selic.index.to_period('M').to_timestamp()
        
        df_ipca = _baixar_serie_sgs(sgs, 'IPCA', 433, str_data_inicio).apply(pd.to_numeric, errors='coerce').fillna(0) / 100.0
        df_ipca.index = df_ipca.index.to_period('M').to_timestamp()
        
        inicio_tl = max(pd.to_datetime('2024-08-01'), pd.to_datetime(str_data_inicio))
        df_tl = _baixar_serie_sgs(sgs, 'TAXA_LEGAL', 29543, inicio_tl.strftime('%Y-%m-%d')).apply(pd.to_numeric, errors='coerce').fillna(0) / 100.0
        df_tl.index = df_tl.index.to_period('M').to_timestamp()
        
        df_ipca_e = _baixar_serie_sgs(sgs, 'IPCA_E', 10764, str_data_inicio).apply(pd.to_numeric, errors='coerce').fillna(0) / 100.0
        df_ipca_e.index = df_ipca_e.index.to_period('M').to_timestamp()
        
        df_poup = _indice_so_data_inicial(_baixar_serie_sgs(sgs, 'POUPANCA', 195, str_data_inicio), 'POUPANCA')
        df_poup = df_poup.resample('MS').first().apply(pd.to_numeric, errors='coerce').fillna(0) / 100.0
        df_poup.index = df_poup.index.to_period('M').to_timestamp()
        
        dados = {'SELIC': df_selic, 'IPCA': df_ipca, 'TAXA_LEGAL': df_tl, 'IPCA_E': df_ipca_e, 'POUPANCA': df_poup}
        verificar_cobertura_bcb(dados, data_minima, "API do Banco Central")

        try:
            PASTA_TABELAS.mkdir(parents=True, exist_ok=True)
            _gravar_cache_bcb(pd.concat([df_selic, df_ipca, df_tl, df_ipca_e, df_poup], axis=1))
            logging.info("Cache das taxas do Banco Central atualizado com sucesso.")
        except Exception as e_cache:
            logging.warning(f"Não foi possível salvar o cache do BCB: {e_cache}")

        logging.info(f"[BCB] taxas obtidas da API desde {str_data_inicio}.")
        return dados

    except Exception as e:
        if not ARQUIVO_CACHE_BCB.exists():
            raise Exception(f"Sem conexão API do Banco Central e não há cache local disponível.\nDetalhe: {e}")
        logging.info(f"Falha na API do BCB ({e}). Carregando taxas a partir do cache local.")
        try:
            dados = _ler_cache_bcb()
        except Exception as e_cache_read:
            raise Exception(f"Sem conexão com BCB e falha ao ler o cache de segurança.\nErro BCB: {e}\nErro Cache: {e_cache_read}")
        try:
            verificar_cobertura_bcb(dados, data_minima, "Cache local do BCB")
        except CoberturaBCBInsuficienteError as e_cobertura:
            # Calcular com meses faltando daria fatores 1,0 nesses meses, em silêncio. Melhor não gerar o laudo.
            logging.error(f"[BCB] cálculo recusado: {e_cobertura}")
            raise Exception(f"Não foi possível obter as taxas do Banco Central para todo o período do cálculo.\n"
                            f"{e_cobertura}\nTente novamente quando a conexão com o BCB estiver disponível.\nErro BCB: {e}")
        logging.info(f"[BCB] taxas obtidas do cache local; cobertura conferida desde {data_minima}.")
        return dados

# --- 3. MOTORES MATEMÁTICOS ---
class TaxasBCBSobDemanda:
    """Taxas do Banco Central buscadas só quando alguma fórmula lê a primeira série.

    Antes, todo cálculo consultava o BCB logo no início, qualquer que fosse a regra. Um cálculo só
    com R1 (tabela da CGJ/TJMG + juros de 1% a.m., art. 406 do CC na redação anterior à Lei
    14.905/24) não usa nenhuma taxa do BCB, mas era recusado quando a API e o cache falhavam.
    Buscar na primeira leitura, e não por uma lista de "regras que usam o BCB", evita que uma
    regra esquecida na lista receba taxas vazias (fator 1,0 sem aviso). A busca e a conferência de
    cobertura (carregar_taxas_bcb) são as mesmas de antes e acontecem no máximo uma vez.
    """

    def __init__(self, data_minima):
        self._data_minima = data_minima
        self._dados = None

    @property
    def consultado(self) -> bool:
        """Indica se as taxas já foram buscadas (na API ou no cache)."""
        return self._dados is not None

    def __getitem__(self, serie):
        if self._dados is None:
            logging.info(f"[BCB] uma regra do cálculo usa taxas do Banco Central; consultando desde {self._data_minima}.")
            self._dados = carregar_taxas_bcb(self._data_minima)
        return self._dados[serie]

    def registrar_se_nao_usado(self):
        """Registra no log quando o cálculo terminou sem precisar do BCB (rastreabilidade)."""
        if self._dados is None:
            logging.info("[BCB] nenhuma regra do cálculo usou taxas do Banco Central; API e cache não consultados.")

# Fator do mês de validade da tabela: o valor já está em moeda desse mês.
FATOR_TJMG_MES_DE_VALIDADE = 1.0

def _indice_tjmg_do_mes(df_tjmg, mes):
    """Fator da tabela da CGJ/TJMG para o mês (dia 1º).

    A tabela "válida para novembro" termina em outubro: o fator de cada mês leva o valor até o mês
    de validade, e o de outubro já contém o INPC de outubro. O mês de validade não aparece na
    tabela porque o fator dele é 1,0. Antes, o motor usava nele o último fator da tabela, o que
    anulava a correção do último mês.
    """
    if mes in df_tjmg.index:
        return float(df_tjmg.loc[mes, 'ÍNDICE'])
    if mes > df_tjmg.index[-1]:
        return FATOR_TJMG_MES_DE_VALIDADE
    raise ValueError(f"A tabela do TJMG não tem o índice de {mes:%m/%Y}.")

def obter_fator_tjmg(df_tjmg, data_inicio, data_fim):
    """Fator de correção monetária pela tabela da CGJ/TJMG entre os meses das duas datas."""
    if df_tjmg is None: return 1.0
    d_ini, d_fim = _mes_inicial(data_inicio), _mes_inicial(data_fim)
    mes_validade = df_tjmg.index[-1] + pd.DateOffset(months=1)
    if d_fim > mes_validade + pd.DateOffset(months=1): raise ValueError(f"A Tabela TJMG está defasada!")
    if d_fim > mes_validade:
        # Normal até a publicação da tabela do mês (segunda quinzena): a correção para na validade.
        logging.warning(f"[TJMG] tabela válida para {mes_validade:%m/%Y}, cálculo até {d_fim:%m/%Y}: "
                        f"falta a correção de {mes_validade:%m/%Y}.")
    return _indice_tjmg_do_mes(df_tjmg, d_ini) / _indice_tjmg_do_mes(df_tjmg, d_fim)

def calc_tjmg_juros(df_tjmg, data_cm, data_juros, data_calculo):
    fator_cm = obter_fator_tjmg(df_tjmg, data_cm, data_calculo)
    fator_juros = max(0, (data_calculo.year - data_juros.year) * 12 + (data_calculo.month - data_juros.month)) * 0.01 if pd.notna(data_juros) and data_juros <= data_calculo else 0.0
    return fator_cm, fator_juros

def calc_selic_pura(df_bcb, data_cm, data_juros, data_calculo):
    if df_bcb is None: return 1.0, 0.0
    data_cm_mes, data_calc_mes = pd.to_datetime(f"{data_cm.year}-{data_cm.month:02d}-01"), pd.to_datetime(f"{data_calculo.year}-{data_calculo.month:02d}-01")
    if pd.isna(data_juros) or data_juros > data_calculo: return (1 + df_bcb['IPCA'].loc[(df_bcb['IPCA'].index >= data_cm_mes) & (df_bcb['IPCA'].index <= data_calc_mes), 'IPCA']).prod(), 0.0
    data_juros_mes = pd.to_datetime(f"{data_juros.year}-{data_juros.month:02d}-01")
    fator_ipca = (1 + df_bcb['IPCA'].loc[(df_bcb['IPCA'].index >= data_cm_mes) & (df_bcb['IPCA'].index < data_juros_mes), 'IPCA']).prod() if data_cm_mes < data_juros_mes else 1.0
    fator_selic = (1 + df_bcb['SELIC'].loc[(df_bcb['SELIC'].index >= max(data_cm_mes, data_juros_mes)) & (df_bcb['SELIC'].index <= data_calc_mes), 'SELIC']).prod()
    return fator_ipca, (fator_selic - 1.0)

def calc_tjmg_juros_selic(df_tjmg, df_bcb, data_cm, data_juros, data_calculo):
    data_corte, corte_mes = pd.to_datetime("2024-08-30"), pd.to_datetime("2024-08-01")
    if data_cm >= data_corte: return calc_selic_pura(df_bcb, data_cm, data_juros, data_calculo)
    f_cm_1 = obter_fator_tjmg(df_tjmg, data_cm, data_corte)
    jur_1 = max(0, (data_corte.year - data_juros.year) * 12 + (data_corte.month - data_juros.month)) * 0.01 if pd.notna(data_juros) and data_juros < data_corte else 0.0
    data_calc_mes = pd.to_datetime(f"{data_calculo.year}-{data_calculo.month:02d}-01")
    f_cm_2 = 1.0
    if data_calc_mes > corte_mes and df_bcb is not None:
        inicio_selic = corte_mes + pd.DateOffset(months=1)
        f_cm_2 = (1 + df_bcb['SELIC'].loc[(df_bcb['SELIC'].index >= inicio_selic) & (df_bcb['SELIC'].index <= data_calc_mes), 'SELIC']).prod()
    return f_cm_1 * f_cm_2, jur_1

def calc_tjmg_leinova(df_tjmg, df_bcb, data_cm, data_juros, data_calculo):
    data_corte, corte_mes = pd.to_datetime("2024-08-30"), pd.to_datetime("2024-08-01")
    if data_cm >= data_corte: return calc_leinova_pura(df_bcb, data_cm, data_juros, data_calculo)
    f_cm_1 = obter_fator_tjmg(df_tjmg, data_cm, data_corte)
    jur_1 = max(0, (data_corte.year - data_juros.year) * 12 + (data_corte.month - data_juros.month)) * 0.01 if pd.notna(data_juros) and data_juros < data_corte else 0.0
    data_calc_mes = pd.to_datetime(f"{data_calculo.year}-{data_calculo.month:02d}-01")
    f_cm_2, jur_2 = 1.0, 0.0
    if data_calc_mes > corte_mes and df_bcb is not None:
        f_cm_2 = (1 + df_bcb['IPCA'].loc[(df_bcb['IPCA'].index > corte_mes) & (df_bcb['IPCA'].index <= data_calc_mes), 'IPCA']).prod()
        if pd.notna(data_juros) and data_juros <= data_calculo:
            df_p = df_bcb['SELIC'].join(df_bcb['IPCA'], how='inner')
            df_p = df_p.loc[(df_p.index > max(corte_mes, pd.to_datetime(f"{data_juros.year}-{data_juros.month:02d}-01"))) & (df_p.index <= data_calc_mes)]
            df_p['TAXA_LEGAL'] = (df_p['SELIC'] - df_p['IPCA']).clip(lower=0)
            jur_2 = df_p['TAXA_LEGAL'].sum()
    return f_cm_1 * f_cm_2, jur_1 + jur_2

def calc_selic_leinova(df_bcb, data_cm, data_juros, data_calculo):
    if df_bcb is None: return 1.0, 0.0
    corte, corte_mes = pd.to_datetime("2024-08-30"), pd.to_datetime("2024-08-01")
    if data_cm >= corte: return calc_leinova_pura(df_bcb, data_cm, data_juros, data_calculo)
    data_cm_mes = pd.to_datetime(f"{data_cm.year}-{data_cm.month:02d}-01")
    data_calc_mes = pd.to_datetime(f"{data_calculo.year}-{data_calculo.month:02d}-01")
    d_jur_m = pd.to_datetime(f"{data_juros.year}-{data_juros.month:02d}-01") if pd.notna(data_juros) else pd.NaT
    f_cm_1 = 1.0
    if pd.notna(d_jur_m) and data_cm_mes < d_jur_m:
        # A fase 1 termina em 08/2024. Se os juros só começam depois do corte, o IPCA desta fase
        # vai apenas até 08/2024; os meses seguintes já são cobertos pelo IPCA da fase 2 (f_cm_2).
        # Sem esse limite, o IPCA de 09/2024 até o início dos juros era contado duas vezes.
        fim_ipca_fase1 = min(d_jur_m, corte_mes + pd.DateOffset(months=1))
        f_cm_1 = (1 + df_bcb['IPCA'].loc[(df_bcb['IPCA'].index >= data_cm_mes) & (df_bcb['IPCA'].index < fim_ipca_fase1), 'IPCA']).prod()
        f_cm_1 *= (1 + df_bcb['SELIC'].loc[(df_bcb['SELIC'].index >= d_jur_m) & (df_bcb['SELIC'].index <= corte_mes), 'SELIC']).prod()
    else:
        f_cm_1 = (1 + df_bcb['SELIC'].loc[(df_bcb['SELIC'].index >= data_cm_mes) & (df_bcb['SELIC'].index <= corte_mes), 'SELIC']).prod()
    f_cm_2, jur_2 = 1.0, 0.0
    if data_calc_mes > corte_mes:
        f_cm_2 = (1 + df_bcb['IPCA'].loc[(df_bcb['IPCA'].index > corte_mes) & (df_bcb['IPCA'].index <= data_calc_mes), 'IPCA']).prod()
        inicio_jur_2 = corte_mes + pd.DateOffset(months=1)
        if pd.notna(data_juros):
            inicio_jur_2 = max(inicio_jur_2, d_jur_m)
            if inicio_jur_2 <= data_calc_mes:
                df_p = df_bcb['SELIC'].join(df_bcb['IPCA'], how='inner')
                df_p = df_p.loc[(df_p.index >= inicio_jur_2) & (df_p.index <= data_calc_mes)]
                df_p['TAXA_LEGAL'] = (df_p['SELIC'] - df_p['IPCA']).clip(lower=0)
                jur_2 = df_p['TAXA_LEGAL'].sum()
    return f_cm_1 * f_cm_2, jur_2

def calc_fazenda_publica(df_bcb, data_cm, data_juros, data_calculo):
    if df_bcb is None: return 1.0, 0.0
    corte, mes_corte = pd.to_datetime("2021-11-30"), pd.to_datetime("2021-12-01")
    f_cm_1, jur_1 = 1.0, 0.0
    if data_cm <= corte:
        fim_f1 = min(pd.to_datetime(f"{data_calculo.year}-{data_calculo.month:02d}-01"), mes_corte)
        f_cm_1 = (1 + df_bcb['IPCA_E'].loc[(df_bcb['IPCA_E'].index >= pd.to_datetime(f"{data_cm.year}-{data_cm.month:02d}-01")) & (df_bcb['IPCA_E'].index < fim_f1), 'IPCA_E']).prod()
        if pd.notna(data_juros) and data_juros <= corte:
            jur_1 = df_bcb['POUPANCA'].loc[(df_bcb['POUPANCA'].index >= pd.to_datetime(f"{data_juros.year}-{data_juros.month:02d}-01")) & (df_bcb['POUPANCA'].index < fim_f1), 'POUPANCA'].sum()
    data_calc_mes = pd.to_datetime(f"{data_calculo.year}-{data_calculo.month:02d}-01")
    f_cm_2 = 1.0
    if data_calc_mes >= mes_corte:
        ini_f2 = max(mes_corte, pd.to_datetime(f"{data_cm.year}-{data_cm.month:02d}-01"))
        if pd.isna(data_juros) or data_juros <= mes_corte:
            f_cm_2 = (1 + df_bcb['SELIC'].loc[(df_bcb['SELIC'].index >= ini_f2) & (df_bcb['SELIC'].index <= data_calc_mes), 'SELIC']).prod()
        else:
            d_jur = pd.to_datetime(f"{data_juros.year}-{data_juros.month:02d}-01")
            f_cm_2 = (1 + df_bcb['IPCA_E'].loc[(df_bcb['IPCA_E'].index >= ini_f2) & (df_bcb['IPCA_E'].index < d_jur), 'IPCA_E']).prod() if ini_f2 < d_jur else 1.0
            f_cm_2 *= (1 + df_bcb['SELIC'].loc[(df_bcb['SELIC'].index >= max(ini_f2, d_jur)) & (df_bcb['SELIC'].index <= data_calc_mes), 'SELIC']).prod()
    return f_cm_1 * f_cm_2, jur_1

def calc_leinova_pura(df_bcb, data_cm, data_juros, data_calculo):
    if df_bcb is None: return 1.0, 0.0
    d_cm_m, d_calc_m = pd.to_datetime(f"{data_cm.year}-{data_cm.month:02d}-01"), pd.to_datetime(f"{data_calculo.year}-{data_calculo.month:02d}-01")
    f_ipca = (1 + df_bcb['IPCA'].loc[(df_bcb['IPCA'].index >= d_cm_m) & (df_bcb['IPCA'].index <= d_calc_m), 'IPCA']).prod()
    juros = 0.0
    if df_bcb is not None and pd.notna(data_juros) and data_juros <= data_calculo:
        d_jur_m = pd.to_datetime(f"{data_juros.year}-{data_juros.month:02d}-01")
        df_periodo = df_bcb['SELIC'].join(df_bcb['IPCA'], how='inner')
        df_periodo = df_periodo.loc[(df_periodo.index >= d_jur_m) & (df_periodo.index <= d_calc_m)]
        df_periodo['TAXA_LEGAL_RETROATIVA'] = (df_periodo['SELIC'] - df_periodo['IPCA']).clip(lower=0)
        juros = df_periodo['TAXA_LEGAL_RETROATIVA'].sum()
    return f_ipca, juros

def calc_tjmg_taxalegal_retroativa(df_tjmg, df_bcb, data_cm, data_juros, data_calculo):
    data_corte = pd.to_datetime("2024-08-30")
    corte_mes = pd.to_datetime("2024-08-01")
    data_calc_mes = pd.to_datetime(f"{data_calculo.year}-{data_calculo.month:02d}-01")
    f_cm_1 = obter_fator_tjmg(df_tjmg, data_cm, data_corte) if data_cm < data_corte else 1.0
    f_cm_2 = 1.0
    if data_calc_mes >= corte_mes and df_bcb is not None:
        inicio_ipca = max(corte_mes, pd.to_datetime(f"{data_cm.year}-{data_cm.month:02d}-01"))
        if inicio_ipca <= data_calc_mes:
            f_cm_2 = (1 + df_bcb['IPCA'].loc[(df_bcb['IPCA'].index >= inicio_ipca) & (df_bcb['IPCA'].index <= data_calc_mes), 'IPCA']).prod()
    f_cm_total = f_cm_1 * f_cm_2
    juros_acumulados = 0.0
    if df_bcb is not None and pd.notna(data_juros) and data_juros <= data_calculo:
        data_juros_mes = pd.to_datetime(f"{data_juros.year}-{data_juros.month:02d}-01")
        df_periodo = df_bcb['SELIC'].join(df_bcb['IPCA'], how='inner')
        df_periodo = df_periodo.loc[(df_periodo.index >= data_juros_mes) & (df_periodo.index <= data_calc_mes)]
        df_periodo['TAXA_LEGAL_RETROATIVA'] = (df_periodo['SELIC'] - df_periodo['IPCA']).clip(lower=0)
        juros_acumulados = df_periodo['TAXA_LEGAL_RETROATIVA'].sum()
    return f_cm_total, juros_acumulados

# Regras cuja correção monetária segue a tabela da CGJ/TJMG até a entrada em vigor da Lei 14.905/24.
REGRAS_TJMG_ATE_LEI_NOVA = ('R3', 'R4', 'R7')
DATA_CORTE_LEI_14905 = "2024-08-30"  # Lei 14.905/2024: novos arts. 389 e 406 do CC (IPCA + taxa legal)

def fator_correcao_monetaria_pura(regra, df_tjmg, df_bcb, data_inicio, data_fim, is_fazenda=False):
    """Retorna somente o fator de correção monetária entre duas datas, sem juros de mora.

    Usado quando a base de cálculo deve ser apenas "atualizada" (por exemplo, honorários
    sobre o valor da causa, art. 85, §2º, do CPC). As funções calc_* devolvem, em algumas
    regras, a Selic dentro do fator de correção; como a Selic embute juros, elas não servem
    para esse fim.

    Índices de correção pura por regra:
    - R1: tabela da CGJ/TJMG em todo o período;
    - R3, R4, R7: tabela da CGJ/TJMG até 08/2024 e IPCA a partir de 09/2024
      (art. 389, parágrafo único, do CC, com a redação da Lei 14.905/24);
    - R2, R5, R6: IPCA em todo o período (mesmo índice que calc_selic_pura usa para o
      período anterior ao início dos juros);
    - Fazenda Pública: IPCA-E até 11/2021 e Selic a partir de 12/2021. Desde a EC 113/2021
      (art. 3º), a Selic é o índice único de correção e mora contra a Fazenda e não há
      como separar os dois componentes.
    """
    if is_fazenda:
        return calc_fazenda_publica(df_bcb, data_inicio, pd.NaT, data_fim)[0]
    if regra == 'R1':
        return obter_fator_tjmg(df_tjmg, data_inicio, data_fim)
    corte = pd.to_datetime(DATA_CORTE_LEI_14905)
    if regra in REGRAS_TJMG_ATE_LEI_NOVA and data_inicio < corte:
        fator_tjmg = obter_fator_tjmg(df_tjmg, data_inicio, min(data_fim, corte))
        if data_fim <= corte:
            return fator_tjmg
        primeiro_mes_ipca = pd.to_datetime("2024-09-01")
        return fator_tjmg * calc_leinova_pura(df_bcb, primeiro_mes_ipca, pd.NaT, data_fim)[0]
    return calc_leinova_pura(df_bcb, data_inicio, pd.NaT, data_fim)[0]

# --- 4. EXPORTAÇÃO PARA PDF ---
def converter_para_pdf(caminho_xlsx):
    caminho_xlsx = Path(caminho_xlsx)
    pasta_saida = caminho_xlsx.parent
    if platform.system() == "Windows":
        caminhos_lo = [r"C:\Program Files\LibreOffice\program\soffice.exe", r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"]
        lo_path = None
        for p in caminhos_lo:
            if os.path.exists(p):
                lo_path = p; break
        if not lo_path: return False
        comando = [lo_path, "--headless", "--convert-to", "pdf", "--outdir", str(pasta_saida), str(caminho_xlsx)]
    else:
        comando = ["libreoffice", "--headless", "--convert-to", "pdf", "--outdir", str(pasta_saida), str(caminho_xlsx)]
    try:
        subprocess.run(comando, check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE)
        return True
    except: return False

# --- FUNÇÕES AUXILIARES BLINDADAS ---
def limpar_moeda(val):
    if isinstance(val, (int, float)):
        return 0.0 if pd.isna(val) else float(val)
    val = str(val).replace('R$', '').replace('$', '').replace(' ', '').strip()
    if not val or val.lower() == 'nan': return 0.0
    if '.' in val and ',' in val: val = val.replace('.', '')
    val = val.replace(',', '.')
    try: return float(val)
    except: return 0.0

class EntradaInvalidaError(ValueError):
    pass

def _vazio(x):
    try:
        if pd.isna(x): return True
    except (TypeError, ValueError): pass
    return isinstance(x, str) and x.strip() == ''

def converter_datas_estrito(serie, aba, coluna):
    saida = []
    for idx, x in serie.items():
        onde = f"Aba '{aba}', linha {int(idx) + 2}, coluna '{coluna}'"
        if _vazio(x): saida.append(pd.NaT); continue
        if isinstance(x, (int, float)) and not isinstance(x, bool):
            raise EntradaInvalidaError(f"{onde}: há um número ({x}) no lugar de uma data. Formate a célula como Data no Excel.")
        dt = pd.to_datetime(pd.Series([x]), format='mixed', dayfirst=True, errors='coerce').iloc[0]
        if pd.isna(dt) or dt.year < 1990 or dt.year > 2100:
            raise EntradaInvalidaError(f"{onde}: não foi possível ler '{x}' como data.")
        saida.append(dt)
    return pd.to_datetime(pd.Series(saida, index=serie.index, dtype=object))

def limpar_moeda_estrito(val, onde):
    if _vazio(val): return 0.0
    if isinstance(val, (int, float)) and not isinstance(val, bool): return float(val)
    t = str(val).replace('R$', '').replace('$', '').replace(' ', '').strip()
    if t.lower() == 'nan': return 0.0
    if '.' in t and ',' in t: t = t.replace('.', '')
    t = t.replace(',', '.')
    try: return float(t)
    except ValueError: raise EntradaInvalidaError(f"{onde}: não foi possível ler '{val}' como valor em reais.")

def parse_percent(val):
    """Converte um percentual em fração (10% -> 0.10).

    Texto (o que a interface grava, como "10", "10%" ou "0,5%") é sempre lido em pontos
    percentuais. Número vindo de célula do Excel em formato de porcentagem chega como fração
    (20% -> 0.2); por isso, número menor ou igual a 1 é tratado como fração.
    Valor ilegível gera erro em vez de virar 100% em silêncio.
    """
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        num = float(val)
        return num if num <= 1 else num / 100.0
    texto = str(val).replace('%', '').replace(',', '.').strip()
    try:
        return float(texto) / 100.0
    except ValueError:
        raise EntradaInvalidaError(f"Percentual inválido: '{val}'. Use um número, como 10 ou 10%.")

# --- MÓDULO ANALÍTICO (VIABILIDADE FINANCEIRA) ---
def analisar_viabilidade_financeira(df_danos, df_custas, jg_adversa=False):
    if df_danos.empty or df_custas.empty:
        return 0.0, "NORMAL", ""
        
    total_pedido = df_danos['Valor Pedido Inicial'].sum()
    if total_pedido <= 0:
        total_pedido = df_danos['Valor Histórico'].sum()
        
    if total_pedido <= 0:
        return 0.0, "NORMAL", ""
        
    total_custas = df_custas['Valor Histórico'].sum()
    proporcao = total_custas / total_pedido
    
    if proporcao >= 0.70:
        nivel = "CRITICO"
        msg = f"Inviabilidade Econômica: Custas históricas (R$ {total_custas:,.2f}) atingiram {proporcao*100:.2f}% do pedido inicial."
    elif proporcao >= 0.50:
        nivel = "ALERTA"
        msg = f"Risco Financeiro: Custas históricas (R$ {total_custas:,.2f}) representam {proporcao*100:.2f}% do pedido inicial."
    elif jg_adversa and total_custas > 0:
        nivel = "ALERTA"
        msg = f"Atenção (Justiça Gratuita): Custas históricas de R$ {total_custas:,.2f} ({proporcao*100:.2f}% do pedido) são Sunk Cost (irrecuperáveis)."
    else:
        nivel = "NORMAL"
        msg = ""
        
    if msg: logging.info(f"[VIABILIDADE] {msg}")
    return proporcao, nivel, msg

def ler_deducoes(xls):
    """Lê a aba 'Deducoes' (bloqueios e depósitos judiciais), ordenada por data.

    Usada pelo módulo padrão e pelo de quebra de acordo. Retorna DataFrame vazio se a aba
    não existir ou estiver vazia.
    """
    if 'Deducoes' not in xls.sheet_names:
        return pd.DataFrame()
    df_ded = pd.read_excel(xls, sheet_name='Deducoes')
    if not {'Data bloqueio/deposito', 'Valor'} <= set(df_ded.columns):
        raise EntradaInvalidaError("A aba 'Deducoes' existe, mas não tem as colunas 'Data bloqueio/deposito' e 'Valor'.")
    df_ded = df_ded.dropna(subset=['Data bloqueio/deposito', 'Valor'], how='all')
    df_ded['Valor'] = pd.Series([limpar_moeda_estrito(x, f"Aba 'Deducoes', linha {int(i)+2}, 'Valor'") for i, x in df_ded['Valor'].items()], index=df_ded.index, dtype=float)
    df_ded['Data bloqueio/deposito'] = converter_datas_estrito(df_ded['Data bloqueio/deposito'], 'Deducoes', 'Data bloqueio/deposito')
    ruim = df_ded[df_ded['Data bloqueio/deposito'].isna() | (df_ded['Valor'] <= 0)]
    if not ruim.empty:
        raise EntradaInvalidaError(f"Aba 'Deducoes', linha {int(ruim.index[0]) + 2}: bloqueio/depósito com data em branco ou valor em branco/zero.")
    return df_ded.sort_values('Data bloqueio/deposito', kind='stable')

ID_PAGAMENTO_PARCIAL = "Pagamento parcial (art. 523, §2º CPC)"
CAMPO_DATA_PAGAMENTO_PARCIAL = 'Data Pagamento Parcial'

def incluir_pagamento_parcial(df_deducoes, valor, data):
    """Inclui o pagamento parcial do art. 523 entre os abatimentos, na data em que foi feito.

    Art. 523, §2º, CPC: havendo pagamento parcial no prazo, multa e honorários de 10% incidem
    só sobre o restante. Critério do escritório: o restante é o saldo atualizado até hoje
    (correção + juros) já líquido do pagamento, que é abatido na sua data (art. 354 CC). Isso
    equivale a apurar a diferença na data do depósito e atualizá-la até hoje.

    Se o mesmo depósito (mesma data e valor) já estiver na Aba 4, não é incluído de novo.
    Retorna (df_deducoes, ja_estava_na_aba_4).
    """
    if not df_deducoes.empty:
        mesmo = df_deducoes[(df_deducoes['Data bloqueio/deposito'].dt.normalize() == data.normalize())
                            & ((df_deducoes['Valor'] - float(valor)).abs() < 0.005)]
        if not mesmo.empty:
            return df_deducoes, True
    linha = pd.DataFrame({'ID / Folha': [ID_PAGAMENTO_PARCIAL], 'Data bloqueio/deposito': [data], 'Valor': [float(valor)]})
    juntos = linha if df_deducoes.empty else pd.concat([df_deducoes, linha], ignore_index=True)
    return juntos.sort_values('Data bloqueio/deposito', kind='stable'), False

def validar_pagamento_parcial(valor, data):
    if valor <= 0 or pd.isna(data):
        raise EntradaInvalidaError("O pagamento voluntário foi marcado como 'Parcial', mas o 'Valor Pagamento Parcial (R$)' ou a 'Data do Pagamento Parcial' não foi preenchido.")

def descricao_abatimento(id_texto):
    if id_texto == ID_PAGAMENTO_PARCIAL:
        return f"(-) {ID_PAGAMENTO_PARCIAL}"
    return f"(-) Bloqueio/Depósito{f' (ID: {id_texto})' if id_texto and id_texto.lower() != 'nan' else ''}"

# --- 5. PROCESSAMENTO CENTRAL ---
def executar_nash(caminho_entrada, arquivo_saida):
    preload_heavy_libs()
    tabela_tjmg = carregar_tjmg()
    xls = pd.ExcelFile(caminho_entrada)
    
    df_param = pd.read_excel(xls, sheet_name='Parametros', header=None, index_col=0)
    def get_param(nome, default=None, is_date=False, df_orig=df_param):
        if df_orig is None or df_orig.empty or df_orig.shape[1] == 0:
            return default
        try: val = df_orig.iloc[:, 0].loc[nome]
        except (KeyError, IndexError): return default
        if pd.isna(val) or str(val).strip() == '': return default
        if is_date:
            if isinstance(val, (int, float)) and not isinstance(val, bool):
                raise EntradaInvalidaError(f"Data inválida no campo '{nome}': há um número ({val}) no lugar de uma data. Formate a célula como Data.")
            try:
                dt = pd.to_datetime(val, dayfirst=True)
                if dt.year < 1900 or dt.year > 2100: raise ValueError
                return dt
            except Exception: raise EntradaInvalidaError(f"Data inválida no campo '{nome}'.")
        return val

    data_calculo = pd.Timestamp.today()

    # Modo 4 (sucumbência do cliente): cálculo em módulo próprio (docs/decisoes/0001). O motor é
    # passado como parâmetro para evitar import circular e funcionar também via linha de comando.
    if str(get_param('Modo de Cálculo', '')).strip().upper() == 'SUCUMBENCIA_CLIENTE':
        import sucumbencia
        try:
            return sucumbencia.executar(xls, get_param, caminho_entrada, arquivo_saida, tabela_tjmg,
                                        sys.modules[__name__], data_calculo)
        except sucumbencia.EntradaSucumbenciaError as e:
            raise EntradaInvalidaError(str(e)) from e

    tem_acordo = False
    df_acordo = pd.DataFrame()
    modalidade_acordo = ""
    if 'Acordo_Params' in xls.sheet_names:
        df_acordo = pd.read_excel(xls, sheet_name='Acordo_Params', header=None, index_col=0)
        modalidade_acordo = str(get_param('Modalidade de Vencimento', '1. Com Vencimento Antecipado (Conta Corrente / Art. 354 CC)', df_orig=df_acordo)).strip()
        data_inad = get_param('Data do Inadimplemento', df_orig=df_acordo, is_date=True)
        data_acordo_orig = get_param('Data do Acordo Original', df_orig=df_acordo, is_date=True)
        val_conf_check = limpar_moeda(get_param('Valor Original Confessado (Sem Desconto)', 0.0, df_orig=df_acordo))
        # Se for Modalidade 3 (Sem Vencimento Antecipado) e não houver Valor Original Confessado preenchido, usa o módulo padrão da Aba 2
        if not (modalidade_acordo.startswith("3.") and val_conf_check <= 0):
            if pd.notna(data_inad) or pd.notna(data_acordo_orig) or val_conf_check > 0:
                tem_acordo = True

    if tem_acordo:
        processo = str(get_param('Processo', 'N/A'))
        regra_pos = str(get_param('Regra de Atualização Pós-Quebra', 'R1', df_orig=df_acordo)).split(' - ')[0].strip().upper()
        valor_confessado = limpar_moeda(get_param('Valor Original Confessado (Sem Desconto)', 0.0, df_orig=df_acordo))
        multa_perc = parse_percent(get_param('Multa Moratória Contratual (%)', 20, df_orig=df_acordo))
        hon_perc = parse_percent(get_param('Honorários de Retomada/Execução (%)', 20, df_orig=df_acordo))
        base_multa_param = str(get_param('Base da Multa Contratual', '1. Sobre o Saldo Atualizado', df_orig=df_acordo))
        base_hon_param = str(get_param('Base dos Honorários', '1. Sobre o Saldo Atualizado', df_orig=df_acordo))
        prop_custas_ac = parse_percent(get_param('Proporção Custas (%)', 100))

        status_523_ac = str(get_param('Pagamento Voluntário 15d', '')).strip().upper()
        inadimplemento_total_ac = status_523_ac in ['NÃO', 'NAO']
        # Antes, "Parcial" era tratado como "Não" (multa sobre o total, sem descontar o pagamento).
        inadimplemento_parcial_ac = status_523_ac == 'PARCIAL'
        valor_parcial_ac = limpar_moeda_estrito(get_param('Valor Pagamento Parcial (R$)', 0.0), "Parâmetro 'Valor Pagamento Parcial (R$)'")
        data_parcial_ac = get_param(CAMPO_DATA_PAGAMENTO_PARCIAL, is_date=True)
        if inadimplemento_parcial_ac:
            validar_pagamento_parcial(valor_parcial_ac, data_parcial_ac)
        jg = str(get_param('Justiça Gratuita', '')).strip().upper() == 'SIM'

        try:
            df_pagas = pd.read_excel(xls, sheet_name='Acordo_Pagas').dropna(subset=['Valor Pago (R$)'], how='any')
            df_pagas['Valor Pago (R$)'] = df_pagas['Valor Pago (R$)'].apply(limpar_moeda)
            df_pagas['Data do Pagamento'] = pd.to_datetime(df_pagas['Data do Pagamento'], format='mixed', dayfirst=True, errors='coerce')
            df_pagas = df_pagas[df_pagas['Valor Pago (R$)'] > 0].sort_values('Data do Pagamento', kind='stable')
            total_pago = df_pagas['Valor Pago (R$)'].sum()
        except Exception:
            df_pagas = pd.DataFrame()
            total_pago = 0.0

        # Leitura das Custas Pós-Acordo (Aba 3 - Custas)
        df_custas_todas = pd.DataFrame()
        if 'Custas' in xls.sheet_names:
            try:
                df_c_raw = pd.read_excel(xls, sheet_name='Custas').dropna(subset=['Data Desembolso', 'Valor Histórico'], how='all')
                if not df_c_raw.empty:
                    df_c_raw['Valor Histórico'] = pd.Series([limpar_moeda(x) for x in df_c_raw['Valor Histórico']], index=df_c_raw.index, dtype=float)
                    df_c_raw['Data Desembolso'] = converter_datas_estrito(df_c_raw['Data Desembolso'], 'Custas', 'Data Desembolso')
                    df_custas_todas = df_c_raw[(df_c_raw['Data Desembolso'].notna()) & (df_c_raw['Valor Histórico'] > 0)].copy()
            except Exception as e_cust:
                logging.warning(f"Aviso ao ler custas na quebra de acordo: {e_cust}")

        # Bloqueios/depósitos judiciais (Aba 4). Antes eram ignorados neste módulo.
        df_bloqueios = ler_deducoes(xls)
        if inadimplemento_parcial_ac:
            df_bloqueios, parcial_ja_na_aba4 = incluir_pagamento_parcial(df_bloqueios, valor_parcial_ac, data_parcial_ac)
            logging.info(f"[ART523] acordo pagamento_parcial data={data_parcial_ac:%d/%m/%Y} ja_lancado_na_aba4={parcial_ja_na_aba4}")

        # Determinação das datas base do acordo
        if pd.isna(data_acordo_orig):
            if not df_pagas.empty and pd.notna(df_pagas['Data do Pagamento'].min()):
                data_acordo_orig = df_pagas['Data do Pagamento'].min()
            elif pd.notna(data_inad):
                data_acordo_orig = data_inad
            else:
                data_acordo_orig = data_calculo

        if pd.isna(data_inad):
            data_inad = data_acordo_orig

        if not df_bloqueios.empty and df_bloqueios['Data bloqueio/deposito'].min() < data_inad:
            raise EntradaInvalidaError("Há bloqueio/depósito (Aba 4) ou pagamento parcial do art. 523 com data anterior à Data do Inadimplemento. Valores pagos antes da quebra devem ser lançados como parcela paga na Aba 5.")

        # Data de apuração da dívida: hoje ou, havendo bloqueios, a data do 1º bloqueio. Nesse caso a
        # dívida (saldo + multa + honorários + custas + art. 523) é consolidada nessa data e os bloqueios
        # são imputados primeiro nos juros e depois no capital (art. 354 do CC), como no módulo padrão.
        tem_bloqueio = not df_bloqueios.empty
        data_apuracao = df_bloqueios['Data bloqueio/deposito'].iloc[0] if tem_bloqueio else data_calculo

        datas_min_list = [d for d in [data_acordo_orig, data_inad] if pd.notna(d)]
        if not df_custas_todas.empty:
            datas_min_list.append(df_custas_todas['Data Desembolso'].min())
        df_bcb = TaxasBCBSobDemanda(min(datas_min_list) if datas_min_list else data_inad)

        def get_fator_acordo(regra_alvo, d_cm, d_jur, d_calc):
            if regra_alvo == 'R1': return calc_tjmg_juros(tabela_tjmg, d_cm, d_jur, d_calc)
            elif regra_alvo == 'R2': return calc_selic_pura(df_bcb, d_cm, d_jur, d_calc)
            elif regra_alvo == 'R3': return calc_tjmg_juros_selic(tabela_tjmg, df_bcb, d_cm, d_jur, d_calc)
            elif regra_alvo == 'R4': return calc_tjmg_leinova(tabela_tjmg, df_bcb, d_cm, d_jur, d_calc)
            elif regra_alvo == 'R5': return calc_selic_leinova(df_bcb, d_cm, d_jur, d_calc)
            elif regra_alvo == 'R6': return calc_leinova_pura(df_bcb, d_cm, d_jur, d_calc)
            elif regra_alvo == 'R7': return calc_tjmg_taxalegal_retroativa(tabela_tjmg, df_bcb, d_cm, d_jur, d_calc)
            else: return calc_tjmg_juros(tabela_tjmg, d_cm, d_jur, d_calc)

        def fator_cm_custas(d_ini, d_fim):
            """Correção das custas pela regra do acordo (TJMG nas regras com tabela TJMG; sem juros)."""
            if regra_pos in ['R1', 'R3', 'R4', 'R7']:
                return obter_fator_tjmg(tabela_tjmg, d_ini, d_fim)
            return get_fator_acordo(regra_pos, d_ini, pd.NaT, d_fim)[0]

        # Custas desembolsadas até a data de apuração entram na consolidação; as posteriores são
        # lançadas na conta gráfica na data do desembolso.
        df_custas_ac = pd.DataFrame()
        total_custas_ac = 0.0
        df_custas_tardias = pd.DataFrame()
        if not df_custas_todas.empty:
            df_custas_ac = df_custas_todas[df_custas_todas['Data Desembolso'] <= data_apuracao].copy()
            df_custas_tardias = df_custas_todas[df_custas_todas['Data Desembolso'] > data_apuracao].sort_values('Data Desembolso', kind='stable')
        if not df_custas_ac.empty:
            df_custas_ac['Fator CM'] = 1.0
            df_custas_ac['Exigível'] = 0.0
            for idx_c, row_c in df_custas_ac.iterrows():
                f_cm_c = fator_cm_custas(row_c['Data Desembolso'], data_apuracao)
                val_c_corr = round(float(row_c['Valor Histórico']) * f_cm_c * prop_custas_ac, 2)
                df_custas_ac.at[idx_c, 'Fator CM'] = f_cm_c
                df_custas_ac.at[idx_c, 'Exigível'] = 0.0 if jg else val_c_corr
            total_custas_ac = round(df_custas_ac['Exigível'].sum(), 2)

        evolucao_cc = []
        usa_conta_corrente = modalidade_acordo.startswith("1.") and not df_pagas.empty
        # Na conta corrente, parcelas pagas depois da data de apuração viram abatimentos na conta gráfica.
        df_pagas_tardias = pd.DataFrame()
        if usa_conta_corrente:
            df_pagas_tardias = df_pagas[df_pagas['Data do Pagamento'] > data_apuracao]
            df_pagas_ate_apuracao = df_pagas[df_pagas['Data do Pagamento'] <= data_apuracao]
            usa_conta_corrente = not df_pagas_ate_apuracao.empty
            if not usa_conta_corrente:
                df_pagas_tardias = pd.DataFrame()  # no abatimento nominal todas as parcelas já são descontadas
        base_evolucao = min(data_acordo_orig, df_pagas['Data do Pagamento'].iloc[0]) if usa_conta_corrente else data_inad

        def _fator_delta_cm(d1, d2):
            if d2 <= d1:
                return 1.0
            cm1, _ = get_fator_acordo(regra_pos, base_evolucao, base_evolucao, d1)
            cm2, _ = get_fator_acordo(regra_pos, base_evolucao, base_evolucao, d2)
            return (cm2 / cm1) if cm1 > 0 else 1.0

        def _taxa_juros_periodo(d1, d2):
            dias = max(0, (d2 - d1).days)
            if dias <= 0:
                return 0, 0.0
            if regra_pos in ['R1', 'R3', 'R4']:
                # Juros moratórios de 1% a.m. simples, pro rata die (1%/30 por dia)
                return dias, (0.01 * (dias / 30.0))
            _, j1 = get_fator_acordo(regra_pos, base_evolucao, base_evolucao, d1)
            _, j2 = get_fator_acordo(regra_pos, base_evolucao, base_evolucao, d2)
            return dias, max(0.0, j2 - j1)

        def _fator_delta_custas(d1, d2):
            if d2 <= d1:
                return 1.0
            c1, c2 = fator_cm_custas(base_evolucao, d1), fator_cm_custas(base_evolucao, d2)
            return (c2 / c1) if c1 > 0 else 1.0

        if usa_conta_corrente:
            # Evolução Mês a Mês / Evento a Evento (Art. 354 do Código Civil)
            pagas_agrupadas = df_pagas_ate_apuracao.groupby('Data do Pagamento', as_index=False).agg({
                'Valor Pago (R$)': 'sum',
                'Identificação / Parcela': lambda s: ' + '.join(str(v) for v in s if str(v).strip())
            }).sort_values('Data do Pagamento')

            data_inicio_cc = base_evolucao
            princ_atual = float(valor_confessado)
            jur_atual = 0.0
            ult_data = data_inicio_cc

            for _, r_pag in pagas_agrupadas.iterrows():
                dt_pag = r_pag['Data do Pagamento']
                vl_pag = float(r_pag['Valor Pago (R$)'])
                desc_ev = str(r_pag['Identificação / Parcela'])

                f_delta = _fator_delta_cm(ult_data, dt_pag)
                princ_corr = round(princ_atual * f_delta, 2)
                jur_ant_corr = round(jur_atual * f_delta, 2)
                dias_p, tx_j = _taxa_juros_periodo(ult_data, dt_pag)
                jur_periodo = round(princ_corr * tx_j, 2)
                jur_acum = round(jur_ant_corr + jur_periodo, 2)

                imp_juros = round(min(vl_pag, jur_acum), 2)
                imp_princ = round(vl_pag - imp_juros, 2)
                princ_pos = round(max(0.0, princ_corr - imp_princ), 2)
                jur_pos = round(max(0.0, jur_acum - imp_juros), 2)

                evolucao_cc.append({
                    "data": dt_pag,
                    "evento": desc_ev,
                    "princ_corr": princ_corr,
                    "dias": dias_p,
                    "juros_acum": jur_acum,
                    "valor_pago": vl_pag,
                    "imp_juros": imp_juros,
                    "imp_princ": imp_princ,
                    "princ_pos": princ_pos,
                    "juros_pos": jur_pos
                })
                princ_atual = princ_pos
                jur_atual = jur_pos
                ult_data = dt_pag

            if data_apuracao > ult_data:
                f_delta = _fator_delta_cm(ult_data, data_apuracao)
                princ_corr = round(princ_atual * f_delta, 2)
                jur_ant_corr = round(jur_atual * f_delta, 2)
                dias_p, tx_j = _taxa_juros_periodo(ult_data, data_apuracao)
                jur_periodo = round(princ_corr * tx_j, 2)
                jur_acum = round(jur_ant_corr + jur_periodo, 2)

                evolucao_cc.append({
                    "data": data_apuracao,
                    "evento": "Atualização até o 1º Bloqueio/Depósito" if tem_bloqueio else "Atualização na Data-Base (Sem Pagamento)",
                    "princ_corr": princ_corr,
                    "dias": dias_p,
                    "juros_acum": jur_acum,
                    "valor_pago": 0.0,
                    "imp_juros": 0.0,
                    "imp_princ": 0.0,
                    "princ_pos": princ_corr,
                    "juros_pos": jur_acum
                })
                princ_atual = princ_corr
                jur_atual = jur_acum

            total_pago_consolidacao = float(df_pagas_ate_apuracao['Valor Pago (R$)'].sum())
            saldo_devedor_base = max(0.0, valor_confessado - total_pago_consolidacao)
            f_cm_ac, _ = get_fator_acordo(regra_pos, data_inicio_cc, data_inicio_cc, data_apuracao)
            saldo_atualizado_princ = princ_atual
            saldo_atualizado_juros = jur_atual
            f_jur_ac = (saldo_atualizado_juros / saldo_atualizado_princ) if saldo_atualizado_princ > 0 else 0.0
            subtotal_atualizado = round(saldo_atualizado_princ + saldo_atualizado_juros, 2)
        else:
            # Modalidade 2: Abatimento Nominal na Data do Inadimplemento
            total_pago_consolidacao = total_pago
            saldo_devedor_base = max(0.0, valor_confessado - total_pago)
            f_cm_ac, f_jur_ac = get_fator_acordo(regra_pos, data_inad, data_inad, data_apuracao)
            saldo_atualizado_princ = round(saldo_devedor_base * f_cm_ac, 2)
            saldo_atualizado_juros = round(saldo_atualizado_princ * f_jur_ac, 2)
            subtotal_atualizado = round(saldo_atualizado_princ + saldo_atualizado_juros, 2)

        # Multa e Honorários Contratuais calculados sobre o saldo atualizado (sem efeito cascata de um sobre o outro)
        if str(base_multa_param).startswith("2"):
            valor_multa = round(valor_confessado * multa_perc, 2)
            texto_multa = f"(+) Multa Moratória Contratual ({multa_perc*100:g}% sobre o valor original confessado):"
        else:
            valor_multa = round(subtotal_atualizado * multa_perc, 2)
            texto_multa = f"(+) Multa Moratória Contratual ({multa_perc*100:g}% sobre o saldo atualizado):"

        if str(base_hon_param).startswith("2"):
            valor_hon = round(valor_confessado * hon_perc, 2)
            texto_hon = f"(+) Honorários de Execução/Retomada ({hon_perc*100:g}% sobre o valor original confessado):"
        else:
            valor_hon = round(subtotal_atualizado * hon_perc, 2)
            texto_hon = f"(+) Honorários de Execução/Retomada ({hon_perc*100:g}% sobre o saldo atualizado):"

        total_acordo_quebrado = round(subtotal_atualizado + valor_multa + valor_hon + total_custas_ac, 2)

        # Inadimplemento total: multa/honorários do 523 sobre a dívida consolidada. No parcial, incidem
        # depois, sobre o saldo restante atualizado até hoje (art. 523, §2º, CPC) - ver abaixo.
        multa_523 = round(total_acordo_quebrado * 0.10, 2) if inadimplemento_total_ac else 0.0
        hon_523 = round(total_acordo_quebrado * 0.10, 2) if (inadimplemento_total_ac and not jg) else 0.0

        total_geral = round(total_acordo_quebrado + multa_523 + hon_523, 2)

        historico_bloqueios = []
        if tem_bloqueio:
            total_geral = evoluir_conta_grafica_acordo(
                data_apuracao, data_calculo, saldo_atualizado_princ + valor_multa + valor_hon + multa_523 + hon_523,
                total_custas_ac, saldo_atualizado_juros, df_bloqueios, df_pagas_tardias, df_custas_tardias,
                0.0 if jg else prop_custas_ac, _fator_delta_cm, _taxa_juros_periodo, _fator_delta_custas, historico_bloqueios
            )
            logging.info(f"[ACORDO] bloqueios={len(df_bloqueios)} imputacao=art.354 consolidacao={data_apuracao:%d/%m/%Y} saldo_final={total_geral:.2f}")

        multa_523_parcial = hon_523_parcial = 0.0
        if inadimplemento_parcial_ac and total_geral > 0:
            base_restante = total_geral
            multa_523_parcial = round(base_restante * 0.10, 2)
            hon_523_parcial = 0.0 if jg else round(base_restante * 0.10, 2)
            ultimo = historico_bloqueios[-1]
            principal_hist, custas_hist, juros_hist = ultimo[2], ultimo[3], ultimo[4]
            principal_hist = round(principal_hist + multa_523_parcial, 2)
            total_geral = round(total_geral + multa_523_parcial, 2)
            historico_bloqueios.append((data_calculo, "(+) Multa Art. 523, §2º CPC (10% s/ saldo restante)", principal_hist, custas_hist, juros_hist, 0.0, total_geral))
            if hon_523_parcial > 0:
                principal_hist = round(principal_hist + hon_523_parcial, 2)
                total_geral = round(total_geral + hon_523_parcial, 2)
                historico_bloqueios.append((data_calculo, "(+) Honorários Art. 523, §2º CPC (10% s/ saldo restante)", principal_hist, custas_hist, juros_hist, 0.0, total_geral))

        gerar_laudo_acordo(
            processo, data_inad, regra_pos, valor_confessado, total_pago_consolidacao, saldo_devedor_base,
            f_cm_ac, f_jur_ac, saldo_atualizado_princ, saldo_atualizado_juros, subtotal_atualizado,
            multa_perc, valor_multa, hon_perc, valor_hon, multa_523, hon_523, total_geral,
            df_pagas, arquivo_saida, data_acordo_orig=data_acordo_orig,
            modalidade_acordo=modalidade_acordo, evolucao_cc=evolucao_cc,
            df_custas_ac=df_custas_ac, total_custas_ac=total_custas_ac, texto_multa=texto_multa, texto_hon=texto_hon,
            historico_bloqueios=historico_bloqueios, data_apuracao=data_apuracao
        )
        df_bcb.registrar_se_nao_usado()
        custas_analytics = round(total_custas_ac, 2)
        honorarios_analytics = round(valor_hon + hon_523 + hon_523_parcial, 2)
        creditos_analytics = round(subtotal_atualizado + valor_multa + multa_523, 2)
        if tem_bloqueio:
            # Com bloqueios, os créditos do cliente são o saldo final menos custas e honorários.
            creditos_analytics = round(max(0.0, total_geral - custas_analytics - honorarios_analytics), 2)
        return {
            "proporcao": 0.0,
            "nivel": "NORMAL",
            "mensagem": "",
            "total_creditos_atualizado": creditos_analytics,
            "total_custas_atualizado": custas_analytics,
            "total_honorarios_atualizado": honorarios_analytics
        }

    # --- MÓDULO PADRÃO ---
    processo = str(get_param('Processo', 'N/A'))
    atuacao = str(get_param('Atuação', 'RÉU')).strip().upper() 
    data_transito_c, teve_transito = get_param('Data do Trânsito', is_date=True), pd.notna(get_param('Data do Trânsito', is_date=True))
    data_sentenca = get_param('Data da Sentença', is_date=True)
    
    jg_adversa = str(get_param('Justiça Gratuita', '')).strip().upper() == 'SIM'
    
    status_pagamento_15d = str(get_param('Pagamento Voluntário 15d', '')).strip().upper()
    houve_inadimplemento_total = status_pagamento_15d in ['NÃO', 'NAO']
    houve_inadimplemento_parcial = status_pagamento_15d == 'PARCIAL'
    valor_pago_parcial = limpar_moeda_estrito(get_param('Valor Pagamento Parcial (R$)', 0.0), "Parâmetro 'Valor Pagamento Parcial (R$)'")
    
    is_fazenda = str(get_param('Fazenda Pública', 'NÃO')).strip().upper() == 'SIM'
    if is_fazenda:
        houve_inadimplemento_total = False
        houve_inadimplemento_parcial = False
        
    houve_inadimplemento = houve_inadimplemento_total or houve_inadimplemento_parcial
    data_pago_parcial = get_param(CAMPO_DATA_PAGAMENTO_PARCIAL, is_date=True)
    if houve_inadimplemento_parcial:
        validar_pagamento_parcial(valor_pago_parcial, data_pago_parcial)

    hon_perc = parse_percent(get_param('Honorários Sucumbência (%)', get_param('Honorários Sucumbência', 10.0)))
    hon_fixo = limpar_moeda_estrito(get_param('Honorários Fixos (R$)', 0.0), "Parâmetro 'Honorários Fixos (R$)'")
    valor_causa = limpar_moeda_estrito(get_param('Valor Causa Original', 0.0), "Parâmetro 'Valor Causa Original'")
    
    termo_juros_raw = str(get_param('Termo Inicial Juros', 'DESEMBOLSO')).strip().upper()
    data_citacao, data_evento = get_param('Data da Citação', is_date=True), get_param('Data do Evento', is_date=True)
    data_propositura = get_param('Data Propositura', is_date=True)

    base_hon = str(get_param('Base Honorários', 'CONDENAÇÃO')).strip().upper()
    prop_hon, prop_custas = parse_percent(get_param('Proporção Honorários (%)', 100)), parse_percent(get_param('Proporção Custas (%)', 100))

    # Honorários sobre o valor da causa exigem o valor e a data de propositura (termo inicial da
    # correção). Antes, sem esses dados o motor passava em silêncio para "% sobre a condenação"
    # (que inclui juros), e o laudo continuava indicando "Valor da Causa" como base.
    hon_sobre_valor_causa = base_hon == 'VALOR DA CAUSA'
    if hon_sobre_valor_causa and (valor_causa <= 0 or pd.isna(data_propositura)):
        raise EntradaInvalidaError("A base dos honorários é 'VALOR DA CAUSA', mas o 'Valor Causa Original' ou a 'Data Propositura' não foi preenchido.")

    df_danos = pd.read_excel(xls, sheet_name='Danos').dropna(subset=['Descrição'], how='any')
    df_danos['Valor Histórico'] = pd.Series([limpar_moeda_estrito(x, f"Aba 'Danos', linha {int(i)+2}, 'Valor Histórico'") for i, x in df_danos['Valor Histórico'].items()], index=df_danos.index, dtype=float)
    if 'Valor Pedido Inicial' not in df_danos.columns: df_danos['Valor Pedido Inicial'] = 0.0
    df_danos['Valor Pedido Inicial'] = pd.Series([limpar_moeda_estrito(x, f"Aba 'Danos', linha {int(i)+2}, 'Valor Pedido Inicial'") for i, x in df_danos['Valor Pedido Inicial'].items()], index=df_danos.index, dtype=float)
    df_danos['Valor Atualizado'] = 0.0
    df_danos['Fator CM'] = 1.0
    df_danos['Fator Juros'] = 0.0
    
    if 'Data Desembolso' not in df_danos.columns: df_danos['Data Desembolso'] = pd.NaT
    if 'Data do Pedido' not in df_danos.columns: df_danos['Data do Pedido'] = pd.NaT
    if 'Data Juros' not in df_danos.columns: df_danos['Data Juros'] = pd.NaT
    for col_data in ['Data Desembolso', 'Data do Pedido', 'Data Juros']:
        df_danos[col_data] = converter_datas_estrito(df_danos[col_data], 'Danos', col_data)
    df_danos.loc[(df_danos['Valor Histórico'] == 0) & (df_danos['Data Desembolso'].isna()), 'Data Desembolso'] = df_danos['Data do Pedido']
    sem_data = df_danos[(df_danos['Valor Histórico'] > 0) & (df_danos['Data Desembolso'].isna())]
    if not sem_data.empty:
        raise EntradaInvalidaError(f"Aba 'Danos', linha {int(sem_data.index[0]) + 2} ('{sem_data.iloc[0]['Descrição']}'): há Valor Histórico mas a Data Desembolso está em branco.")
    
    # O termo inicial dos juros escolhido precisa ter a data correspondente preenchida.
    # (salvo se todos os itens tiverem 'Data Juros' própria). Antes, a data em branco fazia o motor calcular sem juros, sem avisar.
    termo_juros_datas = {'PROPOSITURA': ('Data Propositura', data_propositura), 'CITA': ('Data da Citação', data_citacao),
                         'EVENTO': ('Data do Evento', data_evento), 'TRÂNSITO': ('Data do Trânsito', data_transito_c),
                         'TRANSITO': ('Data do Trânsito', data_transito_c)}
    itens_sem_data_juros = df_danos[(df_danos['Valor Histórico'] > 0) & df_danos['Data Juros'].isna()]
    for chave_termo, (campo_termo, data_termo) in termo_juros_datas.items():
        if chave_termo in termo_juros_raw and pd.isna(data_termo) and not itens_sem_data_juros.empty:
            raise EntradaInvalidaError(f"O termo inicial dos juros é '{termo_juros_raw.title()}', mas o campo '{campo_termo}' está em branco.")

    df_custas = pd.read_excel(xls, sheet_name='Custas').dropna(subset=['Data Desembolso', 'Valor Histórico'], how='all')
    df_custas = df_custas[~df_custas['Descrição'].astype(str).str.contains(r'\[SUNK\]', case=False, na=False)]
    df_custas['Valor Histórico'] = pd.Series([limpar_moeda_estrito(x, f"Aba 'Custas', linha {int(i)+2}, 'Valor Histórico'") for i, x in df_custas['Valor Histórico'].items()], index=df_custas.index, dtype=float)
    df_custas['Data Desembolso'] = converter_datas_estrito(df_custas['Data Desembolso'], 'Custas', 'Data Desembolso')
    custa_sem_data = df_custas[(df_custas['Valor Histórico'] != 0) & (df_custas['Data Desembolso'].isna())]
    if not custa_sem_data.empty:
        raise EntradaInvalidaError(f"Aba 'Custas', linha {int(custa_sem_data.index[0]) + 2}: há valor mas a Data Desembolso está em branco.")
    df_custas = df_custas[df_custas['Data Desembolso'].notna()].copy()
    df_custas['Exigível'] = 0.0
    df_custas['Fator CM'] = 1.0
    df_custas['Fator Juros'] = 0.0

    proporcao_custas, nivel_alerta_custas, msg_alerta_custas = analisar_viabilidade_financeira(df_danos, df_custas, jg_adversa)

    datas =pd.concat([df_danos['Data Desembolso'], df_custas['Data Desembolso'], pd.Series([data_citacao, data_evento, data_propositura])]).dropna()
    df_bcb = TaxasBCBSobDemanda(datas.min() if not datas.empty else pd.NaT)
    data_transicao = pd.to_datetime('2024-08-30')
    
    REGRAS_VALIDAS = ['R1','R2','R3','R4','R5','R6','R7']
    def _regra_valida(txt):
        t = str(txt).strip().upper()
        return t if t in REGRAS_VALIDAS else ('R2' if 'SELIC' in t else None)
    _pesos = {}
    for _, _r in df_danos.iterrows():
        _g = _regra_valida(_r.get('Regra', ''))
        if _g: _pesos[_g] = _pesos.get(_g, 0.0) + abs(float(_r['Valor Histórico']))
    regra_predominante = sorted(_pesos.items(), key=lambda kv: (-kv[1], kv[0]))[0][0] if _pesos else 'R6'
    def resolver_regra(txt): return _regra_valida(txt) or regra_predominante

    def get_fator_calculo(regra_alvo, d_cm, d_jur, d_calc):
        if is_fazenda: return calc_fazenda_publica(df_bcb, d_cm, d_jur, d_calc)
        elif regra_alvo == 'R1': return calc_tjmg_juros(tabela_tjmg, d_cm, d_jur, d_calc)
        elif regra_alvo == 'R2': return calc_selic_pura(df_bcb, d_cm, d_jur, d_calc)
        elif regra_alvo == 'R3': return calc_tjmg_juros_selic(tabela_tjmg, df_bcb, d_cm, d_jur, d_calc)
        elif regra_alvo == 'R4': return calc_tjmg_leinova(tabela_tjmg, df_bcb, d_cm, d_jur, d_calc)
        elif regra_alvo == 'R5': return calc_selic_leinova(df_bcb, d_cm, d_jur, d_calc)
        elif regra_alvo == 'R6': return calc_leinova_pura(df_bcb, d_cm, d_jur, d_calc)
        elif regra_alvo == 'R7': return calc_tjmg_taxalegal_retroativa(tabela_tjmg, df_bcb, d_cm, d_jur, d_calc)
        else: return calc_selic_pura(df_bcb, d_cm, d_jur, d_calc)

    for idx, row in df_danos.iterrows():
        data_cm = row['Data Desembolso']
        if pd.isna(data_cm): continue
        valor = float(row['Valor Histórico'])
        regra_txt = str(row.get('Regra', '')).strip().upper()
        regra = resolver_regra(regra_txt)
        
        if is_fazenda: df_danos.at[idx, 'Desc_Regra'] = "Faz. Pub. (EC 113)"
        elif regra == 'R1': df_danos.at[idx, 'Desc_Regra'] = "TJMG + Juros 1%"
        elif regra == 'R2': df_danos.at[idx, 'Desc_Regra'] = "Taxa Selic"
        elif regra == 'R3': df_danos.at[idx, 'Desc_Regra'] = "TJMG + 1% até 08/24; após, Selic"
        elif regra == 'R4': df_danos.at[idx, 'Desc_Regra'] = "TJMG + 1% até 08/24; após, Lei 14.905"
        elif regra == 'R5': df_danos.at[idx, 'Desc_Regra'] = "Selic até 08/24; após, Lei 14.905"
        elif regra == 'R6': df_danos.at[idx, 'Desc_Regra'] = "Lei 14.905/24"
        elif regra == 'R7': df_danos.at[idx, 'Desc_Regra'] = "TJMG(CM); Taxa Legal Retroativa (Juros)"
        else: df_danos.at[idx, 'Desc_Regra'] = "Selic"
        
        data_juros_base = data_propositura if 'PROPOSITURA' in termo_juros_raw else data_citacao if 'CITA' in termo_juros_raw else data_evento if 'EVENTO' in termo_juros_raw else data_transito_c if 'TRÂNSITO' in termo_juros_raw or 'TRANSITO' in termo_juros_raw else data_cm
        data_juros = row['Data Juros'] if pd.notna(row['Data Juros']) else data_juros_base
            
        f_cm, f_jur = get_fator_calculo(regra, data_cm, data_juros, data_calculo)

        val_princ = valor * f_cm
        val_jur = val_princ * f_jur
        val_final_item = val_princ + val_jur
        df_danos.at[idx, 'Valor Atualizado'] = val_final_item
        df_danos.at[idx, 'Fator CM'] = f_cm
        df_danos.at[idx, 'Fator Juros'] = f_jur
        
        is_transicao = regra in ['R3', 'R4', 'R5', 'R7']
        
        if regra in ['R4', 'R5', 'R6']: nome_r2 = "IPCA + Taxa Legal (Lei 14.905/24)"
        elif regra in ['R2', 'R3']: nome_r2 = "Taxa Selic (Correção e Juros)"
        elif regra == 'R7': nome_r2 = "IPCA + Taxa Legal Retroativa"
        else: nome_r2 = "Novo Regime"
        
        if is_transicao and data_cm < data_transicao:
            f_cm_1, f_jur_1 = get_fator_calculo(regra, data_cm, data_juros, data_transicao)
            if regra in ['R3', 'R4']: nome_r1 = "Tabela TJMG + Juros 1% a.m."
            elif regra == 'R5': nome_r1 = "Taxa Selic (Correção e Juros)"
            elif regra == 'R7': nome_r1 = "Tabela TJMG (Sem Juros)"
            else: nome_r1 = "Regime Antigo"
            
            subtotal_fase1 = valor * f_cm_1 * (1 + f_jur_1)
            df_danos.at[idx, 'Fase1_CM'] = f_cm_1
            df_danos.at[idx, 'Fase1_Jur'] = f_jur_1
            df_danos.at[idx, 'Fase1_Subtotal'] = subtotal_fase1
            
            if regra == 'R3':
                fator_selic_fase2 = f_cm / f_cm_1 if f_cm_1 > 0 else 1.0
                df_danos.at[idx, 'Fase2_IPCA'] = 1.0
                df_danos.at[idx, 'Fase2_TL'] = fator_selic_fase2 - 1.0
            else:
                df_danos.at[idx, 'Fase2_IPCA'] = f_cm / f_cm_1 if f_cm_1 > 0 else 1.0
                df_danos.at[idx, 'Fase2_TL'] = f_jur - f_jur_1
                
            df_danos.at[idx, 'Acrecismo'] = val_final_item - subtotal_fase1
            df_danos.at[idx, 'Tem_Transicao'] = True
            df_danos.at[idx, 'Regra_Fase1'] = nome_r1
            df_danos.at[idx, 'Regra_Fase2'] = nome_r2
        else:
            df_danos.at[idx, 'Fase1_Subtotal'] = valor if data_cm >= data_transicao else val_final_item
            df_danos.at[idx, 'Fase1_CM'] = 1.0 if data_cm >= data_transicao else f_cm
            df_danos.at[idx, 'Fase1_Jur'] = 0.0 if data_cm >= data_transicao else f_jur
            df_danos.at[idx, 'Fase2_IPCA'] = f_cm if data_cm >= data_transicao else 1.0
            df_danos.at[idx, 'Fase2_TL'] = f_jur if data_cm >= data_transicao else 0.0
            df_danos.at[idx, 'Acrecismo'] = val_final_item - valor if data_cm >= data_transicao else 0.0
            df_danos.at[idx, 'Tem_Transicao'] = is_transicao and (data_cm < data_transicao)
            df_danos.at[idx, 'Regra_Fase1'] = "Desembolso após 08/2024 (Sem Fase 1)" if data_cm >= data_transicao else nome_r2
            df_danos.at[idx, 'Regra_Fase2'] = nome_r2 if data_cm >= data_transicao else "-"
        
        v_pedido = float(row['Valor Pedido Inicial'])
        if 'AUTOR' not in atuacao and v_pedido > 0 and pd.notna(row['Data do Pedido']):
            data_ped = row['Data do Pedido']
            f_cm_ped, f_jur_ped = get_fator_calculo(regra, data_ped, data_juros, data_calculo)
            risco_princ = v_pedido * f_cm_ped
            risco_atualizado_total = risco_princ + (risco_princ * f_jur_ped)
            df_danos.at[idx, 'Risco Atual'] = risco_atualizado_total
            df_danos.at[idx, 'Proveito'] = max(0, risco_atualizado_total - val_final_item)

    juros_custas_param = str(get_param('Juros sobre Custas', 'Sim')).strip().upper()
    aplica_juros_custas = 'NÃO' not in juros_custas_param and 'NAO' not in juros_custas_param
    transito_valido_custas = teve_transito and (pd.isna(data_propositura) or data_transito_c >= data_propositura)

    for idx, row in df_custas.iterrows():
        data_cm_c = row['Data Desembolso']
        if pd.isna(data_cm_c): continue
        data_jur_c = max(data_transito_c, data_cm_c) if (transito_valido_custas and aplica_juros_custas) else pd.NaT
        if is_fazenda:
            f_cm, f_jur = calc_fazenda_publica(df_bcb, data_cm_c, data_jur_c, data_calculo)
            nome_base_regra = "Fazenda P."
        else:
            f_cm, f_jur = calc_leinova_pura(df_bcb, data_cm_c, data_jur_c, data_calculo)
            nome_base_regra = "Lei 14.905/24"
            
        if not aplica_juros_custas or not transito_valido_custas:
            f_jur = 0.0
            if not aplica_juros_custas:
                nome_base_regra += " (Sem Juros)"
            
        val_princ = (row['Valor Histórico'] * f_cm) * prop_custas
        val_jur = val_princ * f_jur
        df_custas.at[idx, 'Exigível'] = 0.0 if jg_adversa else val_princ + val_jur
        df_custas.at[idx, 'Fator CM'] = f_cm
        df_custas.at[idx, 'Fator Juros'] = f_jur
        df_custas.at[idx, 'Desc_Regra'] = f"{nome_base_regra} (Trânsito)" if transito_valido_custas else f"{nome_base_regra} (S/ Juros)"

    # O relatório de viabilidade só pode ser gerado depois da atualização de danos e custas.
    # Antes era gerado antes desses cálculos, e a coluna "Valor Atualizado (Hoje)" saía zerada.
    if nivel_alerta_custas in ["ALERTA", "CRITICO"]:
        gerar_relatorio_viabilidade(processo, atuacao, jg_adversa, proporcao_custas, nivel_alerta_custas, df_danos, df_custas, arquivo_saida)

    def honorarios_sobre_valor_causa(data_fim):
        """Honorários sobre o valor da causa corrigido (só correção, sem juros), antes do rateio."""
        f_cm_hon = fator_correcao_monetaria_pura(regra_predominante, tabela_tjmg, df_bcb, data_propositura, data_fim, is_fazenda)
        logging.info(f"[HONORARIOS] base=VALOR DA CAUSA regra={'FAZENDA' if is_fazenda else regra_predominante} fator_cm={f_cm_hon:.7f} percentual={hon_perc:.4f}")
        return (valor_causa * f_cm_hon) * hon_perc

    df_deducoes = ler_deducoes(xls)
    if houve_inadimplemento_parcial:
        df_deducoes, parcial_ja_na_aba4 = incluir_pagamento_parcial(df_deducoes, valor_pago_parcial, data_pago_parcial)
        logging.info(f"[ART523] pagamento_parcial data={data_pago_parcial:%d/%m/%Y} ja_lancado_na_aba4={parcial_ja_na_aba4}")
    tem_deducao = not df_deducoes.empty

    total_final_processo = 0.0
    creditos_analytics = 0.0
    custas_analytics = round(df_custas['Exigível'].sum(), 2) if not df_custas.empty else 0.0
    honorarios_analytics = 0.0
    
    if not tem_deducao:
        total_princ_danos = sum([r['Valor Atualizado'] / (1 + r['Fator Juros']) for _, r in df_danos.iterrows() if r['Valor Histórico']>0])
        total_juros_danos = df_danos['Valor Atualizado'].sum() - total_princ_danos
        
        total_princ_custas = total_juros_custas = 0.0
        for idx, row in df_custas.iterrows():
            if jg_adversa: continue
            val_princ = (row['Valor Histórico'] * row['Fator CM']) * prop_custas
            total_princ_custas += val_princ; total_juros_custas += val_princ * row['Fator Juros']

        subtotal_princ = total_princ_danos + total_princ_custas
        subtotal_juros = total_juros_danos + total_juros_custas
        
        hon_calc_princ, hon_calc_juros = 0.0, 0.0
        if hon_sobre_valor_causa:
            hon_calc_princ = honorarios_sobre_valor_causa(data_calculo)
        elif hon_fixo > 0 and pd.notna(data_sentenca):
            f_cm_hon, f_jur_hon = get_fator_calculo(regra_predominante, data_sentenca, data_transito_c if teve_transito else pd.NaT, data_calculo)
            hon_calc_princ = hon_fixo * f_cm_hon; hon_calc_juros = hon_calc_princ * f_jur_hon
        elif hon_fixo > 0: hon_calc_princ = hon_fixo
        else: hon_calc_princ = (total_princ_danos + total_juros_danos) * hon_perc
            
        hon_calc_princ *= prop_hon; hon_calc_juros *= prop_hon
        hon_exigivel_princ = 0.0 if jg_adversa else hon_calc_princ
        hon_exigivel_juros = 0.0 if jg_adversa else hon_calc_juros

        # Pagamento parcial do 523 sempre é tratado como abatimento datado (conta gráfica, abaixo).
        base_multa = subtotal_princ + subtotal_juros + hon_exigivel_princ + hon_exigivel_juros

        valor_multa = (base_multa * 0.10) if houve_inadimplemento else 0.0
        hon_523 = (base_multa * 0.10) if (houve_inadimplemento and not jg_adversa) else 0.0
        
        total_final_processo = base_multa + valor_multa + hon_523
        creditos_analytics = round((total_princ_danos + total_juros_danos) + valor_multa, 2)
        honorarios_analytics = round((hon_exigivel_princ + hon_exigivel_juros) + hon_523, 2)

        gerar_laudo_excel(
            processo, teve_transito, jg_adversa, df_danos, df_custas,
            (subtotal_princ + subtotal_juros), (hon_exigivel_princ + hon_exigivel_juros),
            valor_multa, hon_523, total_final_processo, arquivo_saida,
            houve_inadimplemento, termo_juros_raw, [], base_hon, prop_hon,
            prop_custas, hon_perc, hon_fixo
        )

    else:
        historico_cg = []
        data_corte = df_deducoes.iloc[0]['Data bloqueio/deposito']

        def grupo_de(regra): return 'FAZ' if is_fazenda else regra
        saldos = {}
        def sal(g): return saldos.setdefault(g, [0.0, 0.0])
        def P_tot(): return sum(s[0] for s in saldos.values())
        def J_tot(): return sum(s[1] for s in saldos.values())
        grupo_pred = grupo_de(regra_predominante)

        for idx, row in df_danos.iterrows():
            data_cm = row['Data Desembolso']
            if pd.isna(data_cm) or data_cm > data_corte: continue
            valor = float(row['Valor Histórico'])
            regra = resolver_regra(row.get('Regra', ''))
            data_juros_base = data_propositura if 'PROPOSITURA' in termo_juros_raw else data_citacao if 'CITA' in termo_juros_raw else data_evento if 'EVENTO' in termo_juros_raw else data_transito_c if 'TRÂNSITO' in termo_juros_raw or 'TRANSITO' in termo_juros_raw else data_cm
            data_juros = row['Data Juros'] if pd.notna(row['Data Juros']) else data_juros_base
            f_cm, f_jur = get_fator_calculo(regra, data_cm, data_juros, data_corte)
            val_princ = valor * f_cm
            s = sal(grupo_de(regra)); s[0] += val_princ; s[1] += val_princ * f_jur

        base_condenacao_cg = P_tot() + J_tot()

        for idx, row in df_custas.iterrows():
            data_cm_c = row['Data Desembolso']
            if pd.isna(data_cm_c) or data_cm_c > data_corte or jg_adversa: continue
            data_jur_c = max(data_transito_c, data_cm_c) if (transito_valido_custas and aplica_juros_custas) else pd.NaT
            f_cm, f_jur = calc_fazenda_publica(df_bcb, data_cm_c, data_jur_c, data_corte) if is_fazenda else calc_leinova_pura(df_bcb, data_cm_c, data_jur_c, data_corte)
            if not aplica_juros_custas or not transito_valido_custas: f_jur = 0.0
            val_princ = (row['Valor Histórico'] * f_cm) * prop_custas
            s = sal(grupo_de('R6')); s[0] += val_princ; s[1] += val_princ * f_jur

        historico_cg.append((data_corte, "Atualização até 1º Bloqueio", P_tot(), J_tot(), 0.0, P_tot()+J_tot()))

        hon_suc_princ, hon_suc_jur = 0.0, 0.0
        if hon_sobre_valor_causa and not jg_adversa:
            hon_suc_princ = honorarios_sobre_valor_causa(data_corte) * prop_hon
        elif hon_fixo > 0 and pd.notna(data_sentenca) and not jg_adversa:
            f_cm, f_jur = get_fator_calculo(regra_predominante, data_sentenca, data_transito_c if teve_transito else pd.NaT, data_corte)
            hon_suc_princ = (hon_fixo * f_cm) * prop_hon
            hon_suc_jur = hon_suc_princ * f_jur
        elif hon_fixo > 0 and not jg_adversa: hon_suc_princ = hon_fixo * prop_hon
        elif not jg_adversa: hon_suc_princ = (base_condenacao_cg * hon_perc) * prop_hon

        if hon_suc_princ > 0 or hon_suc_jur > 0:
            s = sal(grupo_pred); s[0] += hon_suc_princ; s[1] += hon_suc_jur
            historico_cg.append((data_corte, f"(+) Honorários Suc. ({f'{hon_perc*100:.0f}%' if hon_fixo==0 else 'Fixos'}{f' rateados a {prop_hon*100:.0f}%' if prop_hon<1.0 else ''})", hon_suc_princ, hon_suc_jur, 0.0, P_tot()+J_tot()))

        hon_523_cg = 0.0
        if houve_inadimplemento_total:
            base_multa = P_tot() + J_tot()
            multa_523 = base_multa * 0.10
            sal(grupo_pred)[0] += multa_523
            historico_cg.append((data_corte, "(+) Multa Art. 523 CPC (10%)", multa_523, 0.0, 0.0, P_tot()+J_tot()))
            if not jg_adversa:
                hon_523 = base_multa * 0.10
                hon_523_cg += hon_523
                sal(grupo_pred)[0] += hon_523
                historico_cg.append((data_corte, "(+) Honorários Art. 523 CPC (10%)", hon_523, 0.0, 0.0, P_tot()+J_tot()))

        historico_cg.append((data_corte, "DÍVIDA CONSOLIDADA (Pré-Bloqueio)", P_tot(), J_tot(), 0.0, P_tot()+J_tot()))

        ultima_data = data_corte

        def avancar_tempo_cg(d_alvo):
            nonlocal ultima_data
            for g, s in saldos.items():
                cm_T1, jur_T1 = get_fator_calculo(g, data_corte, data_corte, ultima_data)
                cm_T2, jur_T2 = get_fator_calculo(g, data_corte, data_corte, d_alvo)
                if g == 'R2' and not is_fazenda:
                    f_cm_delta = (1 + jur_T2) / (1 + jur_T1) if (1 + jur_T1) > 0 else 1.0
                    f_jur_delta = 0.0
                else:
                    f_cm_delta = cm_T2 / cm_T1 if cm_T1 > 0 else 1.0
                    f_jur_delta = jur_T2 - jur_T1
                s[0] = s[0] * f_cm_delta
                s[1] = s[1] * f_cm_delta + s[0] * f_jur_delta
            ultima_data = d_alvo

        def incluir_despesa(nd):
            d_dano = nd['Data Desembolso']
            avancar_tempo_cg(d_dano)
            sal(grupo_de(resolver_regra(nd.get('Regra', ''))))[0] += float(nd['Valor Histórico'])
            historico_cg.append((d_dano, f"(+) Nova Inclusão: {nd['Descrição']}", P_tot(), J_tot(), 0.0, P_tot()+J_tot()))

        def incluir_custa(nc):
            if jg_adversa: return
            d_custa = nc['Data Desembolso']
            avancar_tempo_cg(d_custa)
            val_custa = float(nc['Valor Histórico']) * prop_custas
            sal(grupo_de('R6'))[0] += val_custa
            historico_cg.append((d_custa, f"(+) Custa Processual: {nc['Descrição']}", P_tot(), J_tot(), 0.0, P_tot()+J_tot()))

        for _, row in df_deducoes.iterrows():
            data_ded = row['Data bloqueio/deposito']
            valor_ded = float(row['Valor'])
            id_deposito = str(row.get('ID / Folha', row.get('ID', ''))).strip()
            desc_abatimento = descricao_abatimento(id_deposito)

            despesas_tardias = df_danos[(df_danos['Data Desembolso'] > ultima_data) & (df_danos['Data Desembolso'] <= data_ded) & (df_danos['Valor Histórico'] > 0)].sort_values('Data Desembolso', kind='stable')
            for _, nd in despesas_tardias.iterrows(): incluir_despesa(nd)

            custas_tardias = df_custas[(df_custas['Data Desembolso'] > ultima_data) & (df_custas['Data Desembolso'] <= data_ded) & (df_custas['Valor Histórico'] > 0)].sort_values('Data Desembolso', kind='stable')
            for _, nc in custas_tardias.iterrows(): incluir_custa(nc)

            if data_ded > ultima_data:
                avancar_tempo_cg(data_ded)
                historico_cg.append((data_ded, "Atualização do Saldo", P_tot(), J_tot(), 0.0, P_tot()+J_tot()))

            P0, J0 = P_tot(), J_tot()
            abate_juros = min(valor_ded, J0)
            if J0 > 0:
                for s in saldos.values(): s[1] -= abate_juros * (s[1] / J0)
            abate_princ = valor_ded - abate_juros

            if abate_princ > P0:
                excesso = abate_princ - P0
                for s in saldos.values(): s[0] = 0.0
                historico_cg.append((data_ded, desc_abatimento, 0.0, J_tot(), valor_ded, 0.0))
                historico_cg.append((data_ded, "(!) EXCESSO / RESTITUIR", 0.0, 0.0, excesso, 0.0))
            else:
                if P0 > 0:
                    for s in saldos.values(): s[0] -= abate_princ * (s[0] / P0)
                historico_cg.append((data_ded, desc_abatimento, P_tot(), J_tot(), valor_ded, P_tot()+J_tot()))

        despesas_finais = df_danos[(df_danos['Data Desembolso'] > ultima_data) & (df_danos['Valor Histórico'] > 0)].sort_values('Data Desembolso', kind='stable')
        for _, nd in despesas_finais.iterrows(): incluir_despesa(nd)

        custas_finais = df_custas[(df_custas['Data Desembolso'] > ultima_data) & (df_custas['Valor Histórico'] > 0)].sort_values('Data Desembolso', kind='stable')
        for _, nc in custas_finais.iterrows(): incluir_custa(nc)

        if ultima_data < data_calculo:
            avancar_tempo_cg(data_calculo)
            historico_cg.append((data_calculo, "Atualização Final (Hoje)", P_tot(), J_tot(), 0.0, P_tot()+J_tot()))

        if houve_inadimplemento_parcial and (P_tot() + J_tot()) > 0:
            # O saldo de hoje já está líquido do pagamento parcial, abatido na sua data e
            # atualizado junto com a dívida. Subtrair o valor nominal de novo seria descontá-lo duas vezes.
            base_remanescente = P_tot() + J_tot()
            multa_523 = base_remanescente * 0.10
            sal(grupo_pred)[0] += multa_523
            historico_cg.append((data_calculo, "(+) Multa Art. 523, §2º CPC (10% s/ Saldo Remanescente)", multa_523, 0.0, 0.0, P_tot()+J_tot()))
            if not jg_adversa:
                hon_523 = base_remanescente * 0.10
                hon_523_cg += hon_523
                sal(grupo_pred)[0] += hon_523
                historico_cg.append((data_calculo, "(+) Honorários Art. 523, §2º CPC (10% s/ Saldo Remanescente)", hon_523, 0.0, 0.0, P_tot()+J_tot()))

        total_final_processo = P_tot() + J_tot()
        honorarios_analytics = round(hon_suc_princ + hon_suc_jur + hon_523_cg, 2)
        creditos_analytics = round(max(0.0, total_final_processo - custas_analytics - honorarios_analytics), 2)

        gerar_laudo_excel(
            processo, teve_transito, jg_adversa, df_danos, df_custas,
            0, 0, 0, 0, total_final_processo, arquivo_saida,
            houve_inadimplemento, termo_juros_raw, historico_cg, base_hon,
            prop_hon, prop_custas, hon_perc, hon_fixo
        )

    df_bcb.registrar_se_nao_usado()
    if 'AUTOR' not in atuacao and 'Risco Atual' in df_danos.columns and df_danos['Risco Atual'].sum() > 0:
        gerar_relatorio_exito_cliente(processo, df_danos[df_danos['Risco Atual'] > 0], arquivo_saida)

    return {
        'proporcao': proporcao_custas,
        'nivel': nivel_alerta_custas,
        'mensagem': msg_alerta_custas,
        'total_creditos_atualizado': creditos_analytics,
        'total_custas_atualizado': custas_analytics,
        'total_honorarios_atualizado': honorarios_analytics,
        'valor_evitado_analytics': float(df_danos['Risco Atual'].sum()) if ('Risco Atual' in df_danos.columns and 'AUTOR' not in atuacao) else 0.0
    }

def evoluir_conta_grafica_acordo(data_inicio, data_fim, principal, custas, juros, df_bloqueios, df_pagas_tardias,
                                 df_custas_tardias, prop_custas, fator_delta_cm, taxa_juros_periodo, fator_delta_custas, historico):
    """Evolui a dívida consolidada da quebra de acordo, abatendo bloqueios/depósitos na data de cada um.

    - principal: saldo corrigido + multa e honorários contratuais + multa/honorários do art. 523;
      recebe correção e juros de mora pela regra do acordo.
    - custas: recebem só correção monetária (mesmo critério do cálculo sem bloqueios).
    - Imputação de cada abatimento: primeiro nos juros, depois no capital (art. 354 do CC); o
      capital (principal e custas) é reduzido proporcionalmente.
    - O valor que exceder a dívida é apontado como excesso a restituir.

    Preenche `historico` com tuplas (data, evento, principal, custas, juros, valor_abatido, saldo)
    e retorna o saldo final em data_fim.
    """
    saldo = {'P': float(principal), 'C': float(custas), 'J': float(juros), 'data': data_inicio}

    def total():
        return round(saldo['P'] + saldo['C'] + saldo['J'], 2)

    def registrar(data, evento, abatido=0.0):
        historico.append((data, evento, round(saldo['P'], 2), round(saldo['C'], 2), round(saldo['J'], 2), round(abatido, 2), total()))

    def avancar(data_alvo):
        if data_alvo <= saldo['data']:
            return
        f_cm = fator_delta_cm(saldo['data'], data_alvo)
        _, tx_juros = taxa_juros_periodo(saldo['data'], data_alvo)
        saldo['P'] *= f_cm
        saldo['J'] = saldo['J'] * f_cm + saldo['P'] * tx_juros
        saldo['C'] *= fator_delta_custas(saldo['data'], data_alvo)
        saldo['data'] = data_alvo

    def abater(data, valor, descricao):
        abate_juros = min(valor, saldo['J'])
        saldo['J'] -= abate_juros
        restante = valor - abate_juros
        capital = saldo['P'] + saldo['C']
        if restante > capital:
            excesso = restante - capital
            saldo['P'] = saldo['C'] = 0.0
            registrar(data, descricao, valor)
            historico.append((data, "(!) EXCESSO / RESTITUIR", 0.0, 0.0, 0.0, round(excesso, 2), 0.0))
            return
        if capital > 0:
            saldo['P'] -= restante * saldo['P'] / capital
            saldo['C'] -= restante * saldo['C'] / capital
        registrar(data, descricao, valor)

    registrar(data_inicio, "Dívida consolidada (saldo + multa + honorários + custas)")
    # Ordem no mesmo dia: custas antes dos abatimentos (0), depois parcelas e bloqueios (1).
    eventos = []
    for _, c in df_custas_tardias.iterrows():
        eventos.append((c['Data Desembolso'], 0, 'custa', float(c['Valor Histórico']) * prop_custas, f"(+) Custa: {c.get('Descrição', '')}"))
    for _, pg in df_pagas_tardias.iterrows():
        eventos.append((pg['Data do Pagamento'], 1, 'abate', float(pg['Valor Pago (R$)']), f"(-) Parcela paga: {pg.get('Identificação / Parcela', '')}"))
    for _, b in df_bloqueios.iterrows():
        id_b = str(b.get('ID / Folha', '')).strip()
        eventos.append((b['Data bloqueio/deposito'], 1, 'abate', float(b['Valor']), descricao_abatimento(id_b)))
    for data, _, tipo, valor, descricao in sorted(eventos, key=lambda e: (e[0], e[1])):
        if data > saldo['data']:
            avancar(data)
            registrar(data, "Atualização do saldo")
        if tipo == 'custa':
            saldo['C'] += valor
            registrar(data, descricao)
        else:
            abater(data, valor, descricao)
    if data_fim > saldo['data']:
        avancar(data_fim)
        registrar(data_fim, "Atualização final (hoje)")
    return total()

# --- 6. GERAÇÃO DE RELATÓRIO ESTRATÉGICO INTERNO ---
def gerar_relatorio_viabilidade(processo, atuacao, jg_adversa, proporcao, nivel, df_danos, df_custas, arquivo_saida_base):
    arquivo_saida_base = Path(arquivo_saida_base)
    wb = Workbook()
    ws = wb.active
    tipo = "INVIABILIDADE ECONÔMICA" if nivel == "CRITICO" else "ATENÇÃO FINANCEIRA"
    ws.title = "Visão Estratégica"
    
    f_titulo = Font(name="Arial", size=14, bold=True, color="FFFFFF")
    f_negrito = Font(name="Arial", size=11, bold=True)
    cor_fundo = "FF0000" if nivel == "CRITICO" else "FFC000"
    fundo_alerta = PatternFill(start_color=cor_fundo, end_color=cor_fundo, fill_type="solid")
    fundo_cinza = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
    borda = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
    moeda = 'R$ #,##0.00'

    ws.merge_cells('A1:E1'); ws['A1'] = f"RELATÓRIO GERENCIAL INTERNO - {tipo}"
    ws['A1'].font = f_titulo; ws['A1'].fill = fundo_alerta; ws['A1'].alignment = Alignment(horizontal="center", vertical="center")
    
    ws.merge_cells('A2:E2'); ws['A2'] = f"Processo: {processo}"
    ws['A2'].alignment = Alignment(horizontal="center"); ws['A2'].font = Font(name="Arial", size=10, italic=True)

    ws['A4'] = "Este é um documento de controle estratégico. NÃO JUNTAR AOS AUTOS."
    ws['A4'].font = Font(name="Arial", size=10, bold=True, color="FF0000")

    total_pedido_hist = df_danos['Valor Pedido Inicial'].sum()
    if total_pedido_hist <= 0: total_pedido_hist = df_danos['Valor Histórico'].sum()
    total_custas_hist = df_custas['Valor Histórico'].sum()
    
    total_pedido_atualizado = df_danos['Risco Atual'].sum() if 'Risco Atual' in df_danos.columns else df_danos['Valor Atualizado'].sum()
    total_custas_atualizadas = df_custas['Exigível'].sum() if not df_custas.empty else 0.0

    linha = 6
    cabs = ['Métrica', 'Valor Original (Histórico)', 'Valor Atualizado (Hoje)', 'Comprometimento']
    for col, texto in enumerate(cabs, 1):
        ws.cell(row=linha, column=col, value=texto).font = f_negrito
        ws.cell(row=linha, column=col).fill = fundo_cinza
        ws.cell(row=linha, column=col).border = borda
    
    linha += 1
    ws.cell(row=linha, column=1, value="Expectativa Principal (Pedido)").border = borda
    ws.cell(row=linha, column=2, value=total_pedido_hist).number_format = moeda; ws.cell(row=linha, column=2).border = borda
    ws.cell(row=linha, column=3, value=total_pedido_atualizado).number_format = moeda; ws.cell(row=linha, column=3).border = borda
    ws.cell(row=linha, column=4, value="100%").border = borda
    
    linha += 1
    ws.cell(row=linha, column=1, value="Despesas Adiantadas (Custas)").border = borda
    ws.cell(row=linha, column=2, value=total_custas_hist).number_format = moeda; ws.cell(row=linha, column=2).border = borda
    ws.cell(row=linha, column=3, value=total_custas_atualizadas).number_format = moeda; ws.cell(row=linha, column=3).border = borda
    ws.cell(row=linha, column=4, value=proporcao).number_format = '0.00%'; ws.cell(row=linha, column=4).border = borda; ws.cell(row=linha, column=4).font = f_negrito
    
    linha += 2
    ws.cell(row=linha, column=1, value="ANÁLISE DE RISCO PATRIMONIAL:").font = f_negrito
    linha += 1
    parte_adversa = "Autor" if atuacao == "RÉU" else "Réu"
    
    if jg_adversa:
        msg_risco = f"Oponente ({parte_adversa}) POSSUI Justiça Gratuita. O adiantamento de R$ {total_custas_hist:,.2f} é considerado Sunk Cost (Custo Irrecuperável), pois a exigibilidade ficará suspensa (Art. 98, §3º CPC)."
    else:
        msg_risco = f"Oponente ({parte_adversa}) NÃO possui Justiça Gratuita. Há expectativa legal de reembolso das custas em caso de sucumbência favorável, dependendo de busca patrimonial futura."
        
    ws.cell(row=linha, column=1, value=msg_risco)
    ws.merge_cells(f'A{linha}:E{linha}')
    ws.cell(row=linha, column=1).alignment = Alignment(wrap_text=True)

    ws.column_dimensions['A'].width = 35; ws.column_dimensions['B'].width = 25
    ws.column_dimensions['C'].width = 25; ws.column_dimensions['D'].width = 20
    ws.row_dimensions[linha].height = 45
    
    prefixo = "Relatorio_Inviabilidade_" if nivel == "CRITICO" else "Relatorio_Atencao_"
    nome_base = re.sub(r'^laudo[ _]', prefixo, arquivo_saida_base.name, flags=re.IGNORECASE)
    if nome_base == arquivo_saida_base.name: nome_base = prefixo + arquivo_saida_base.name
    path_final = arquivo_saida_base.parent / nome_base
    contador = 1
    while path_final.exists():
        path_final = path_final.with_name(f"{Path(nome_base).stem} ({contador}){Path(nome_base).suffix}"); contador += 1
    
    wb.save(str(path_final))
    logging.info(f"Relatório estratégico gerado: {path_final.name}")

# --- 7. GERAÇÃO DE ARQUIVOS PRINCIPAIS ---
def gerar_laudo_acordo(processo, data_inad, regra_pos, valor_confessado, total_pago, saldo_base, f_cm, f_jur, val_princ, val_juros, subtotal, multa_perc, val_multa, hon_perc, val_hon, multa_523, hon_523, total_geral, df_pagas, arquivo_saida, data_acordo_orig=None, modalidade_acordo="", evolucao_cc=None, df_custas_ac=None, total_custas_ac=0.0, texto_multa="(+) Multa Moratória Contratual:", texto_hon="(+) Honorários de Execução/Retomada:", historico_bloqueios=None, data_apuracao=None):
    wb = Workbook()
    ws = wb.active
    ws.title = "Quebra de Acordo"
    historico_bloqueios = historico_bloqueios or []
    data_apuracao_txt = data_apuracao.strftime('%d/%m/%Y') if (historico_bloqueios and pd.notna(data_apuracao)) else None

    f_titulo = Font(name="Arial", size=14, bold=True, color="FFFFFF")
    f_negrito = Font(name="Arial", size=11, bold=True)
    f_normal = Font(name="Arial", size=11)
    fundo_escuro = PatternFill(start_color="800000", end_color="800000", fill_type="solid") 
    fundo_cinza = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
    borda = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
    moeda = 'R$ #,##0.00'

    ws.merge_cells('A1:G1'); ws['A1'] = "LAUDO DE CÁLCULO JUDICIAL - DESCUMPRIMENTO DE ACORDO"
    ws['A1'].font = f_titulo; ws['A1'].fill = fundo_escuro; ws['A1'].alignment = Alignment(horizontal="center")
    ws.merge_cells('A2:G2'); ws['A2'] = f"Gerado pelo Nash System v{__version__} em {pd.Timestamp.today().strftime('%d/%m/%Y às %H:%M')}"
    ws['A2'].alignment = Alignment(horizontal="right"); ws['A2'].font = Font(name="Arial", size=9, italic=True)

    ws['A4'] = "Processo:"; ws['B4'] = processo
    ws['A5'] = "Data do Acordo Original:"; ws['B5'] = data_acordo_orig.strftime('%d/%m/%Y') if pd.notna(data_acordo_orig) else "-"
    ws['A6'] = "Data do Inadimplemento:"; ws['B6'] = data_inad.strftime('%d/%m/%Y') if pd.notna(data_inad) else "-"
    ws['D4'] = "Regra Pós-Quebra:"; ws['E4'] = regra_pos
    ws['D5'] = "Sistemática:"; ws['E5'] = modalidade_acordo if modalidade_acordo else "Vencimento Antecipado"
    for r in range(4, 7):
        ws.cell(row=r, column=1).font = f_negrito
        ws.cell(row=r, column=4).font = f_negrito

    linha = 8
    if evolucao_cc:
        ws.merge_cells(f'A{linha}:G{linha}'); ws[f'A{linha}'] = "1. EVOLUÇÃO DO SALDO E IMPUTAÇÃO DOS PAGAMENTOS (ART. 354 DO CÓDIGO CIVIL)"
        ws[f'A{linha}'].font = f_negrito; ws[f'A{linha}'].fill = fundo_cinza; linha += 1
        cabs_cc = ['Data', 'Evento / Parcela', 'Principal Corrigido', 'Juros Acumulados', 'Valor Pago (R$)', 'Principal Após Pgto', 'Juros Após Pgto']
        for i, t in enumerate(cabs_cc, 1):
            ws.cell(row=linha, column=i, value=t).font = f_negrito
            ws.cell(row=linha, column=i).border = borda
            ws.cell(row=linha, column=i).fill = fundo_cinza
            ws.cell(row=linha, column=i).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        linha += 1
        for ev in evolucao_cc:
            ws.cell(row=linha, column=1, value=ev['data'].strftime('%d/%m/%Y')).border = borda
            ws.cell(row=linha, column=2, value=ev['evento']).border = borda
            ws.cell(row=linha, column=3, value=ev['princ_corr']).number_format = moeda; ws.cell(row=linha, column=3).border = borda
            ws.cell(row=linha, column=4, value=ev['juros_acum']).number_format = moeda; ws.cell(row=linha, column=4).border = borda
            ws.cell(row=linha, column=5, value=ev['valor_pago']).number_format = moeda; ws.cell(row=linha, column=5).border = borda
            ws.cell(row=linha, column=6, value=ev['princ_pos']).number_format = moeda; ws.cell(row=linha, column=6).border = borda
            ws.cell(row=linha, column=7, value=ev['juros_pos']).number_format = moeda; ws.cell(row=linha, column=7).border = borda
            linha += 1
        linha += 1
    elif not df_pagas.empty:
        ws.merge_cells(f'A{linha}:G{linha}'); ws[f'A{linha}'] = "1. HISTÓRICO DE PARCELAS PAGAS (AMORTIZAÇÃO)"
        ws[f'A{linha}'].font = f_negrito; ws[f'A{linha}'].fill = fundo_cinza; linha += 1
        cabs_p = ['ID / Parcela', 'Data Pagamento', 'Valor Pago (R$)', '', '', '', '']
        for i, t in enumerate(cabs_p, 1): 
            ws.cell(row=linha, column=i, value=t).font = f_negrito
            if t != '': ws.cell(row=linha, column=i).border = borda
            ws.cell(row=linha, column=i).alignment = Alignment(horizontal="center", vertical="center")
        linha += 1
        for _, r in df_pagas.iterrows():
            ws.cell(row=linha, column=1, value=r['Identificação / Parcela']).border = borda
            ws.cell(row=linha, column=2, value=r['Data do Pagamento'].strftime('%d/%m/%Y') if pd.notna(r['Data do Pagamento']) else "-").border = borda
            ws.cell(row=linha, column=3, value=r['Valor Pago (R$)']).number_format = moeda; ws.cell(row=linha, column=3).border = borda
            linha += 1
        linha += 1

    if df_custas_ac is not None and not df_custas_ac.empty:
        ws.merge_cells(f'A{linha}:G{linha}'); ws[f'A{linha}'] = "2. CUSTAS E DESPESAS PROCESSUAIS PÓS-ACORDO" + (f" (atualizadas até {data_apuracao_txt}, data do 1º bloqueio)" if data_apuracao_txt else "")
        ws[f'A{linha}'].font = f_negrito; ws[f'A{linha}'].fill = fundo_cinza; linha += 1
        cabs_c = ['ID / Folha', 'Descrição da Despesa', 'Data Pagamento', 'Valor Histórico', 'Fator TJMG/CM', 'Valor Atualizado', '']
        for i, t in enumerate(cabs_c, 1):
            if t != '':
                ws.cell(row=linha, column=i, value=t).font = f_negrito
                ws.cell(row=linha, column=i).border = borda
                ws.cell(row=linha, column=i).fill = fundo_cinza
                ws.cell(row=linha, column=i).alignment = Alignment(horizontal="center", vertical="center")
        linha += 1
        for _, rc in df_custas_ac.iterrows():
            ws.cell(row=linha, column=1, value=rc.get('ID / Folha', '')).border = borda
            ws.cell(row=linha, column=2, value=rc.get('Descrição', 'Custa Processual')).border = borda
            ws.cell(row=linha, column=3, value=rc['Data Desembolso'].strftime('%d/%m/%Y')).border = borda
            ws.cell(row=linha, column=4, value=rc['Valor Histórico']).number_format = moeda; ws.cell(row=linha, column=4).border = borda
            ws.cell(row=linha, column=5, value=rc.get('Fator CM', 1.0)).number_format = '0.0000000'; ws.cell(row=linha, column=5).border = borda
            ws.cell(row=linha, column=6, value=rc.get('Exigível', 0.0)).number_format = moeda; ws.cell(row=linha, column=6).border = borda
            linha += 1
        linha += 1

    ws.merge_cells(f'A{linha}:G{linha}'); ws[f'A{linha}'] = f"RESUMO DA DÍVIDA CONSOLIDADA EM {data_apuracao_txt} (DATA DO 1º BLOQUEIO)" if data_apuracao_txt else "RESUMO E ATUALIZAÇÃO DO SALDO DEVEDOR"
    ws[f'A{linha}'].font = f_titulo; ws[f'A{linha}'].fill = fundo_escuro; ws[f'A{linha}'].alignment = Alignment(horizontal="center"); linha += 1

    def add_total(desc, val, negrito=False, dest=False, formato=moeda):
        nonlocal linha; ws.merge_cells(f'A{linha}:F{linha}')
        ws.cell(row=linha, column=1, value=desc).alignment = Alignment(horizontal="right")
        ws.cell(row=linha, column=7, value=val).number_format = formato
        fonte = f_negrito if negrito else f_normal
        ws.cell(row=linha, column=1).font = fonte; ws.cell(row=linha, column=7).font = fonte
        if dest: ws.cell(row=linha, column=1).fill = fundo_cinza; ws.cell(row=linha, column=7).fill = fundo_cinza
        for i in range(1, 8): ws.cell(row=linha, column=i).border = borda
        linha += 1

    add_total("Valor Original Confessado (Reversão de Desconto):", valor_confessado)
    if total_pago > 0: add_total("(-) Soma Nominal das Parcelas Pagas:", total_pago)
    if not evolucao_cc:
        add_total("(=) SALDO DEVEDOR BASE (Na data do Inadimplemento):", saldo_base, True, True)
        add_total("Fator de Correção Monetária Acumulado:", f_cm, formato='0.0000000')
    linha += 1

    add_total("Principal Remanescente Corrigido:", val_princ)
    if not evolucao_cc:
        add_total("Juros de Mora Pós-Quebra Acumulados:", f_jur, formato='0.00%')
    add_total("Juros de Mora Acumulados (1% a.m.):", val_juros)
    add_total("(=) SALDO REMANESCENTE ATUALIZADO (Principal + Juros):", subtotal, True, True)
    linha += 1

    if val_multa > 0: add_total(texto_multa, val_multa)
    if val_hon > 0: add_total(texto_hon, val_hon)
    if total_custas_ac > 0: add_total("(+) Custas e Despesas Pós-Acordo Atualizadas:", total_custas_ac)
    if multa_523 > 0: add_total("(+) Multa Art. 523 CPC (10%):", multa_523)
    if hon_523 > 0: add_total("(+) Honorários Art. 523 CPC (10%):", hon_523)
    if not historico_bloqueios:
        add_total("TOTAL GERAL DEVIDO PELO DESCUMPRIMENTO:", total_geral, True, True)
        linha += 1
    else:
        consolidado = round(subtotal + val_multa + val_hon + total_custas_ac + multa_523 + hon_523, 2)
        add_total(f"(=) DÍVIDA CONSOLIDADA EM {data_apuracao_txt}:", consolidado, True, True)
        linha += 1
        ws.merge_cells(f'A{linha}:G{linha}'); ws[f'A{linha}'] = "3. ABATIMENTO DOS BLOQUEIOS/DEPÓSITOS (IMPUTAÇÃO: JUROS E DEPOIS CAPITAL - ART. 354 CC)"
        ws[f'A{linha}'].font = f_titulo; ws[f'A{linha}'].fill = fundo_escuro; ws[f'A{linha}'].alignment = Alignment(horizontal="center"); linha += 1
        cabs_b = ['Data', 'Evento', 'Principal + Multa + Hon.', 'Custas', 'Juros', 'Valor Abatido', 'Saldo Devedor']
        for i, t in enumerate(cabs_b, 1):
            c = ws.cell(row=linha, column=i, value=t); c.font = f_negrito; c.border = borda; c.fill = fundo_cinza
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        linha += 1
        for data_ev, evento, princ_ev, custas_ev, juros_ev, abatido_ev, saldo_ev in historico_bloqueios:
            ws.cell(row=linha, column=1, value=data_ev.strftime('%d/%m/%Y')).border = borda
            c_ev = ws.cell(row=linha, column=2, value=evento); c_ev.border = borda
            if "RESTITUIR" in evento: c_ev.font = Font(name="Arial", size=11, bold=True, color="FF0000")
            elif "Bloqueio" in evento: c_ev.font = f_negrito
            for col, val in ((3, princ_ev), (4, custas_ev), (5, juros_ev), (7, saldo_ev)):
                ws.cell(row=linha, column=col, value=val).number_format = moeda; ws.cell(row=linha, column=col).border = borda
            c_ab = ws.cell(row=linha, column=6, value=abatido_ev if abatido_ev > 0 else "-")
            c_ab.number_format = moeda if abatido_ev > 0 else 'General'; c_ab.border = borda
            linha += 1
        linha += 1
        add_total("SALDO DEVEDOR FINAL (APÓS BLOQUEIOS/DEPÓSITOS):", total_geral, True, True)
        linha += 1

    ws.column_dimensions['A'].width = 16; ws.column_dimensions['B'].width = 34
    ws.column_dimensions['C'].width = 20; ws.column_dimensions['D'].width = 20
    ws.column_dimensions['E'].width = 18; ws.column_dimensions['F'].width = 20
    ws.column_dimensions['G'].width = 22
    
    ws.print_area = f'A1:G{linha}'; ws.page_setup.fitToWidth = 1; ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE if evolucao_cc else ws.ORIENTATION_PORTRAIT
    
    nome_saida = str(arquivo_saida).replace('laudo ', 'Quebra_de_Acordo_')
    if not nome_saida.endswith('.xlsx'): nome_saida += '.xlsx'
    Path(nome_saida).parent.mkdir(parents=True, exist_ok=True)
    wb.save(nome_saida)
    converter_para_pdf(Path(nome_saida))

def gerar_laudo_excel(processo, teve_transito, jg, df_danos, df_custas, subtotal, hon, multa, hon_523, total, arquivo_saida, houve_inadimplemento, termo_juros_raw, historico, base_hon, prop_hon, prop_custas, hon_perc, hon_fixo, valor_pago_parcial=0.0):
    wb = Workbook()
    ws = wb.active
    ws.title = "Laudo de Liquidação"

    f_titulo = Font(name="Arial", size=14, bold=True, color="FFFFFF")
    f_negrito = Font(name="Arial", size=11, bold=True)
    f_normal = Font(name="Arial", size=11)
    fundo_escuro = PatternFill(start_color="2F5597", end_color="2F5597", fill_type="solid")
    fundo_cinza = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
    borda = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
    moeda = 'R$ #,##0.00'

    ws.merge_cells('A1:H1'); ws['A1'] = f"LAUDO DE CÁLCULO JUDICIAL - NASH SYSTEM"
    ws['A1'].font = f_titulo; ws['A1'].fill = fundo_escuro; ws['A1'].alignment = Alignment(horizontal="center")
    ws.merge_cells('A2:H2'); ws['A2'] = f"Gerado pelo Nash System v{__version__} em {pd.Timestamp.today().strftime('%d/%m/%Y às %H:%M')}"
    ws['A2'].alignment = Alignment(horizontal="right"); ws['A2'].font = Font(name="Arial", size=9, italic=True)

    ws['A4'] = "Processo:"; ws['B4'] = processo
    ws['A5'] = "Termo Juros (Danos):"; ws['B5'] = termo_juros_raw.title()
    ws['A6'] = "Justiça Gratuita (Adversa):"; ws['B6'] = "DEFERIDA (Custas Inexigíveis)" if jg else "NÃO REQUERIDA / INDEFERIDA"
    ws['D4'] = "Base Honorários:"; ws['E4'] = "Valor da Causa (só correção, sem juros)" if base_hon == 'VALOR DA CAUSA' else base_hon.title()
    
    linha_cab = 5
    if prop_hon < 1.0: ws[f'D{linha_cab}'] = "Proporção Hon.:"; ws[f'E{linha_cab}'] = f"{prop_hon*100:.2f}%"; linha_cab += 1
    if prop_custas < 1.0: ws[f'D{linha_cab}'] = "Proporção Custas:"; ws[f'E{linha_cab}'] = f"{prop_custas*100:.2f}%"; linha_cab += 1
    
    ws[f'D{linha_cab}'] = "Perc. Honorários:"
    if hon_fixo > 0: ws[f'E{linha_cab}'] = f"Fixo R$ {hon_fixo:,.2f}".replace(',','_').replace('.',',').replace('_','.')
    else: ws[f'E{linha_cab}'] = f"{hon_perc*100:.0f}%"

    for r in range(4, 7): ws.cell(row=r, column=1).font = f_negrito; ws.cell(row=r, column=4).font = f_negrito

    linha = 8
    tem_transicao_global = df_danos['Tem_Transicao'].any() if 'Tem_Transicao' in df_danos.columns else False

    if tem_transicao_global and not historico:
        ws.merge_cells(f'A{linha}:H{linha}'); ws[f'A{linha}'] = "1. DANOS MATERIAIS - FASE 1: ATÉ 30/08/2024 (Consolidação do Regime Antigo)"
        ws[f'A{linha}'].font = f_negrito; ws[f'A{linha}'].fill = fundo_cinza; linha += 1

        cabs1 = ['ID / Folha', 'Descrição', 'Data Hist.', 'Valor Hist.', 'Fator Acumulado\n(Índice ou Selic)', 'Juros (%)\n(Se houver)', 'Índice Aplicado\n(Fase 1)', 'Subtotal Fase 1']
        for i, t in enumerate(cabs1, 1): 
            ws.cell(row=linha, column=i, value=t).font = f_negrito
            ws.cell(row=linha, column=i).border = borda
            ws.cell(row=linha, column=i).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        linha += 1

        subtotal_fase1_global = 0.0
        for _, r in df_danos.iterrows():
            exibe_data = r['Data Desembolso'].strftime('%d/%m/%Y') if float(r['Valor Histórico']) > 0 and pd.notna(r['Data Desembolso']) else "-" 
            ws.cell(row=linha, column=1, value=r['ID / Folha']).border = borda
            ws.cell(row=linha, column=2, value=r['Descrição']).border = borda
            ws.cell(row=linha, column=3, value=exibe_data).border = borda
            ws.cell(row=linha, column=4, value=r['Valor Histórico']).number_format = moeda; ws.cell(row=linha, column=4).border = borda
            ws.cell(row=linha, column=5, value=r.get('Fase1_CM', 1.0)).number_format = '0.0000000'; ws.cell(row=linha, column=5).border = borda
            ws.cell(row=linha, column=6, value=r.get('Fase1_Jur', 0.0)).number_format = '0.00%'; ws.cell(row=linha, column=6).border = borda
            ws.cell(row=linha, column=7, value=r.get('Regra_Fase1', r.get('Desc_Regra', ''))).border = borda
            
            val_fase1 = r.get('Fase1_Subtotal', r['Valor Atualizado'])
            subtotal_fase1_global += val_fase1
            ws.cell(row=linha, column=8, value=val_fase1).number_format = moeda; ws.cell(row=linha, column=8).border = borda
            linha += 1

        ws.merge_cells(f'A{linha}:G{linha}')
        ws.cell(row=linha, column=1, value="Total Consolidado na Fase 1 (Agosto/2024):").alignment = Alignment(horizontal="right")
        ws.cell(row=linha, column=1).font = f_negrito; ws.cell(row=linha, column=1).fill = fundo_cinza
        ws.cell(row=linha, column=8, value=subtotal_fase1_global).number_format = moeda; ws.cell(row=linha, column=8).font = f_negrito; ws.cell(row=linha, column=8).fill = fundo_cinza
        for i in range(1, 9): ws.cell(row=linha, column=i).border = borda
        linha += 2

        regras_f2_unicas = [str(x) for x in df_danos['Regra_Fase2'].dropna().unique() if str(x) != '-']
        eh_so_selic_f2 = len(regras_f2_unicas) == 1 and "Selic" in regras_f2_unicas[0]
        
        if eh_so_selic_f2:
            titulo_f2 = "1.1. DANOS MATERIAIS - FASE 2: APÓS 30/08/2024 (Atualização e Juros pela Taxa Selic)"
            cabs2 = ['ID / Folha', 'Descrição', 'Base de Cálculo\n(Subtotal Fase 1)', 'Fator CM\n(A partir 09/24)', 'Taxa Selic (%)\n(A partir 09/24)', 'Acréscimo R$\n(Fase 2)', 'Índice Aplicado\n(Fase 2)', 'Valor Atualizado\nFinal']
        else:
            titulo_f2 = "1.1. DANOS MATERIAIS - FASE 2: APÓS 30/08/2024 (Lei 14.905/24 / Regime Pós-08/24)"
            cabs2 = ['ID / Folha', 'Descrição', 'Base de Cálculo\n(Subtotal Fase 1)', 'Fator IPCA / CM\n(A partir 09/24)', 'Taxa Legal / Selic\n(A partir 09/24)', 'Acréscimo R$\n(Fase 2)', 'Índice Aplicado\n(Fase 2)', 'Valor Atualizado\nFinal']

        ws.merge_cells(f'A{linha}:H{linha}'); ws[f'A{linha}'] = titulo_f2
        ws[f'A{linha}'].font = f_negrito; ws[f'A{linha}'].fill = fundo_cinza; linha += 1

        for i, t in enumerate(cabs2, 1): 
            ws.cell(row=linha, column=i, value=t).font = f_negrito
            ws.cell(row=linha, column=i).border = borda
            ws.cell(row=linha, column=i).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        linha += 1

        subtotal_danos = 0.0
        for _, r in df_danos.iterrows():
            ws.cell(row=linha, column=1, value=r['ID / Folha']).border = borda
            ws.cell(row=linha, column=2, value=r['Descrição']).border = borda
            ws.cell(row=linha, column=3, value=r.get('Fase1_Subtotal', r['Valor Atualizado'])).number_format = moeda; ws.cell(row=linha, column=3).border = borda
            ws.cell(row=linha, column=4, value=r.get('Fase2_IPCA', 1.0)).number_format = '0.0000000'; ws.cell(row=linha, column=4).border = borda
            ws.cell(row=linha, column=5, value=r.get('Fase2_TL', 0.0)).number_format = '0.00%'; ws.cell(row=linha, column=5).border = borda
            ws.cell(row=linha, column=6, value=r.get('Acrecismo', 0.0)).number_format = moeda; ws.cell(row=linha, column=6).border = borda
            ws.cell(row=linha, column=7, value=r.get('Regra_Fase2', '-')).border = borda
            
            val_final = r['Valor Atualizado']
            subtotal_danos += val_final
            ws.cell(row=linha, column=8, value=val_final).number_format = moeda; ws.cell(row=linha, column=8).border = borda
            linha += 1

        ws.merge_cells(f'A{linha}:G{linha}')
        ws.cell(row=linha, column=1, value="Subtotal Danos Materiais Atualizados:").alignment = Alignment(horizontal="right")
        ws.cell(row=linha, column=1).font = f_negrito; ws.cell(row=linha, column=1).fill = fundo_cinza
        ws.cell(row=linha, column=8, value=subtotal_danos).number_format = moeda; ws.cell(row=linha, column=8).font = f_negrito; ws.cell(row=linha, column=8).fill = fundo_cinza
        for i in range(1, 9): ws.cell(row=linha, column=i).border = borda
        linha += 2
        num_custas = "2"; num_resumo = "3"
    else:
        ws.merge_cells(f'A{linha}:H{linha}'); ws[f'A{linha}'] = "1. DANOS MATERIAIS E VALORES PRINCIPAIS"
        ws[f'A{linha}'].font = f_negrito; ws[f'A{linha}'].fill = fundo_cinza; linha += 1

        cabs = ['ID / Folha', 'Descrição', 'Data', 'Valor Hist.', 'Fator Acumulado\n(Índice ou Selic)', 'Juros (%)', 'Regra', 'Atualizado (Sem Abatimentos)' if historico else 'Valor Atualizado']
        for i, t in enumerate(cabs, 1): 
            ws.cell(row=linha, column=i, value=t).font = f_negrito
            ws.cell(row=linha, column=i).border = borda
            ws.cell(row=linha, column=i).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        linha += 1

        subtotal_danos = 0.0
        for _, r in df_danos.iterrows():
            exibe_data = r['Data Desembolso'].strftime('%d/%m/%Y') if float(r['Valor Histórico']) > 0 and pd.notna(r['Data Desembolso']) else "-" 
            ws.cell(row=linha, column=1, value=r['ID / Folha']).border = borda
            ws.cell(row=linha, column=2, value=r['Descrição']).border = borda
            ws.cell(row=linha, column=3, value=exibe_data).border = borda
            ws.cell(row=linha, column=4, value=r['Valor Histórico']).number_format = moeda; ws.cell(row=linha, column=4).border = borda
            ws.cell(row=linha, column=5, value=r.get('Fator CM', 1.0)).number_format = '0.0000000'; ws.cell(row=linha, column=5).border = borda
            ws.cell(row=linha, column=6, value=r.get('Fator Juros', 0.0)).number_format = '0.00%'; ws.cell(row=linha, column=6).border = borda
            ws.cell(row=linha, column=7, value=r.get('Desc_Regra', '')).border = borda
            val_display = r['Valor Atualizado']
            subtotal_danos += val_display
            ws.cell(row=linha, column=8, value=val_display).number_format = moeda; ws.cell(row=linha, column=8).border = borda
            linha += 1

        ws.merge_cells(f'A{linha}:G{linha}')
        ws.cell(row=linha, column=1, value="Subtotal Danos Materiais:").alignment = Alignment(horizontal="right")
        ws.cell(row=linha, column=1).font = f_negrito; ws.cell(row=linha, column=1).fill = fundo_cinza
        ws.cell(row=linha, column=8, value=subtotal_danos).number_format = moeda; ws.cell(row=linha, column=8).font = f_negrito; ws.cell(row=linha, column=8).fill = fundo_cinza
        for i in range(1, 9): ws.cell(row=linha, column=i).border = borda
        linha += 2
        num_custas = "2"; num_resumo = "3"

    ws.merge_cells(f'A{linha}:H{linha}'); ws[f'A{linha}'] = f"{num_custas}. CUSTAS E DESPESAS PROCESSUAIS"
    ws[f'A{linha}'].font = f_negrito; ws[f'A{linha}'].fill = fundo_cinza; linha += 1
    
    cabs_custas = ['ID / Folha', 'Descrição', 'Data', 'Valor Hist.', 'Fator Corr.', 'Juros (%)', 'Regra', 'Exigível (Sem Abatimentos)' if historico else 'Atualizado Exigível']
    for i, t in enumerate(cabs_custas, 1): 
        ws.cell(row=linha, column=i, value=t).font = f_negrito
        ws.cell(row=linha, column=i).border = borda
        ws.cell(row=linha, column=i).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    linha += 1
    
    subtotal_custas = 0.0
    for _, r in df_custas.iterrows():
        ws.cell(row=linha, column=1, value=r['ID / Folha']).border = borda
        ws.cell(row=linha, column=2, value=r['Descrição']).border = borda
        ws.cell(row=linha, column=3, value=r['Data Desembolso'].strftime('%d/%m/%Y') if pd.notna(r['Data Desembolso']) else "-").border = borda
        ws.cell(row=linha, column=4, value=r['Valor Histórico']).number_format = moeda; ws.cell(row=linha, column=4).border = borda
        ws.cell(row=linha, column=5, value=r.get('Fator CM', 1.0)).number_format = '0.0000000'; ws.cell(row=linha, column=5).border = borda
        ws.cell(row=linha, column=6, value=r.get('Fator Juros', 0.0)).number_format = '0.00%'; ws.cell(row=linha, column=6).border = borda
        ws.cell(row=linha, column=7, value=r.get('Desc_Regra', '')).border = borda
        val_display_c = r.get('Exigível', 0.0)
        valor_final_c = 0.0 if jg else val_display_c
        subtotal_custas += valor_final_c
        ws.cell(row=linha, column=8, value=valor_final_c).number_format = moeda; ws.cell(row=linha, column=8).border = borda
        linha += 1

    ws.merge_cells(f'A{linha}:G{linha}')
    ws.cell(row=linha, column=1, value="Subtotal Custas:").alignment = Alignment(horizontal="right")
    ws.cell(row=linha, column=1).font = f_negrito; ws.cell(row=linha, column=1).fill = fundo_cinza
    ws.cell(row=linha, column=8, value=subtotal_custas).number_format = moeda; ws.cell(row=linha, column=8).font = f_negrito; ws.cell(row=linha, column=8).fill = fundo_cinza
    for i in range(1, 9): ws.cell(row=linha, column=i).border = borda
    linha += 2

    if historico:
        ws.merge_cells(f'A{linha}:H{linha}'); ws[f'A{linha}'] = f"{num_resumo}. EVOLUÇÃO DA DÍVIDA (AMORTIZAÇÃO CONTA GRÁFICA - Art. 354 CC)"
        ws[f'A{linha}'].font = f_titulo; ws[f'A{linha}'].fill = fundo_escuro; ws[f'A{linha}'].alignment = Alignment(horizontal="center"); linha += 1
        
        ws.merge_cells(f'A{linha}:B{linha}'); ws.merge_cells(f'C{linha}:D{linha}')
        cabs_cg_titles = ['Data', 'Evento', 'Principal Corrigido', 'Juros Acumulados', 'Valor Pago/Bloqueio', 'Saldo Devedor Total']
        ws.cell(row=linha, column=1, value='Data').font = f_negrito; ws.cell(row=linha, column=1).border = borda; ws.cell(row=linha, column=1).fill = fundo_cinza; ws.cell(row=linha, column=1).alignment = Alignment(vertical="center", horizontal="center")
        ws.cell(row=linha, column=2).border = borda; ws.cell(row=linha, column=2).fill = fundo_cinza
        ws.cell(row=linha, column=3, value='Evento').font = f_negrito; ws.cell(row=linha, column=3).border = borda; ws.cell(row=linha, column=3).fill = fundo_cinza; ws.cell(row=linha, column=3).alignment = Alignment(vertical="center", horizontal="center")
        ws.cell(row=linha, column=4).border = borda; ws.cell(row=linha, column=4).fill = fundo_cinza
        for i, t in enumerate(cabs_cg_titles[2:], 5): 
            ws.cell(row=linha, column=i, value=t).font = f_negrito; ws.cell(row=linha, column=i).border = borda; ws.cell(row=linha, column=i).fill = fundo_cinza; ws.cell(row=linha, column=i).alignment = Alignment(horizontal="center", vertical="center")
        linha += 1
        
        for data, evento, princ, jur, pago, saldo in historico:
            ws.merge_cells(f'A{linha}:B{linha}'); ws.merge_cells(f'C{linha}:D{linha}')
            ws.cell(row=linha, column=1, value=data.strftime('%d/%m/%Y')).border = borda; ws.cell(row=linha, column=2).border = borda
            ws.cell(row=linha, column=3, value=evento).border = borda; ws.cell(row=linha, column=4).border = borda
            if "Restituir" in str(evento).title(): ws.cell(row=linha, column=3).font = Font(name="Arial", size=11, bold=True, color="FF0000")
            elif "Bloqueio" in str(evento) or "Depósito" in str(evento): ws.cell(row=linha, column=3).font = f_negrito
            else: ws.cell(row=linha, column=3).font = f_normal
            ws.cell(row=linha, column=5, value=princ).number_format = moeda; ws.cell(row=linha, column=5).border = borda
            ws.cell(row=linha, column=6, value=jur).number_format = moeda; ws.cell(row=linha, column=6).border = borda
            ws.cell(row=linha, column=7, value=pago if pago > 0 else "-").number_format = moeda if pago > 0 else 'General'; ws.cell(row=linha, column=7).border = borda
            ws.cell(row=linha, column=8, value=saldo).number_format = moeda; ws.cell(row=linha, column=8).border = borda; ws.cell(row=linha, column=8).font = f_negrito
            linha += 1
            
        linha += 1; ws.merge_cells(f'A{linha}:G{linha}'); ws.cell(row=linha, column=1, value="SALDO DEVEDOR FINAL DA EXECUÇÃO:").alignment = Alignment(horizontal="right")
        ws.cell(row=linha, column=1).font = f_titulo; ws.cell(row=linha, column=1).fill = fundo_escuro
        ws.cell(row=linha, column=8, value=(historico[-1][5] if historico else 0.0)).number_format = moeda
        ws.cell(row=linha, column=8).font = f_titulo; ws.cell(row=linha, column=8).fill = fundo_escuro
        for i in range(1, 9): ws.cell(row=linha, column=i).border = borda
    else:
        ws.merge_cells(f'A{linha}:H{linha}'); ws[f'A{linha}'] = f"{num_resumo}. RESUMO DA LIQUIDAÇÃO"
        ws[f'A{linha}'].font = f_titulo; ws[f'A{linha}'].fill = fundo_escuro; ws[f'A{linha}'].alignment = Alignment(horizontal="center"); linha += 1

        def add_total(desc, val, negrito=False, dest=False):
            nonlocal linha; ws.merge_cells(f'A{linha}:G{linha}')
            ws.cell(row=linha, column=1, value=desc).alignment = Alignment(horizontal="right"); ws.cell(row=linha, column=8, value=val).number_format = moeda
            fonte = f_negrito if negrito else f_normal
            ws.cell(row=linha, column=1).font = fonte; ws.cell(row=linha, column=8).font = fonte
            if dest: ws.cell(row=linha, column=1).fill = fundo_cinza; ws.cell(row=linha, column=8).fill = fundo_cinza
            for i in range(1, 9): ws.cell(row=linha, column=i).border = borda
            linha += 1

        add_total("SUBTOTAL (Principal + Custas Atualizados):", subtotal, True)
        add_total(f"Honorários Acumulados ({f'{hon_perc*100:.0f}%' if hon_fixo==0 else 'Fixos'}){f' (rateado a {prop_hon*100:.0f}%)' if prop_hon<1.0 else ''}:", hon)
        if valor_pago_parcial > 0:
            add_total("(-) Pagamento Voluntário Parcial (Art. 523, §2º CPC):", valor_pago_parcial)
            add_total("(=) SALDO REMANESCENTE (Base Art. 523 CPC):", max(0.0, (subtotal + hon) - valor_pago_parcial), True)
        if houve_inadimplemento:
            add_total("Multa Art. 523 CPC (10%):", multa); add_total("Honorários Art. 523 CPC (10%):", hon_523)
        add_total("TOTAL GERAL DEVIDO:", total, True, True)
        linha += 1

    larguras_minimas = {'A': 35, 'B': 28, 'C': 14, 'D': 16, 'E': 14, 'F': 12, 'G': 32, 'H': 20}
    for letra_col, larg_min in larguras_minimas.items():
        ws.column_dimensions[letra_col].width = larg_min
    
    ws.print_area = f'A1:H{linha}'; ws.page_setup.fitToWidth = 1; ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    
    nome_saida = str(arquivo_saida)
    if nome_saida.endswith(('.ods', '.xls')): nome_saida = nome_saida.rsplit('.', 1)[0] + '.xlsx'
    path_final = Path(nome_saida)
    path_final.parent.mkdir(parents=True, exist_ok=True)
    if path_final.exists():
        pasta = path_final.parent; nome_base = path_final.stem; ext = path_final.suffix; contador = 1
        while True:
            novo_caminho = pasta / f"{nome_base} ({contador}){ext}"
            if not novo_caminho.exists(): path_final = novo_caminho; break
            contador += 1
            
    wb.save(str(path_final))
    converter_para_pdf(path_final)

def gerar_relatorio_exito_cliente(processo, df_exito, arquivo_saida_base):
    arquivo_saida_base = Path(arquivo_saida_base)
    wb = Workbook()
    ws = wb.active
    ws.title = "Relatório de Êxito"
    
    f_titulo = Font(name="Arial", size=14, bold=True, color="FFFFFF")
    f_negrito = Font(name="Arial", size=11, bold=True)
    f_sucesso = Font(name="Arial", size=12, bold=True, color="107C41") 
    fundo_escuro = PatternFill(start_color="1F3864", end_color="1F3864", fill_type="solid") 
    fundo_cinza = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
    fundo_verde = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    borda = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
    moeda = 'R$ #,##0.00'

    ws.merge_cells('A1:D1'); ws['A1'] = "DEMONSTRATIVO DE PROVEITO ECONÔMICO (ÊXITO)"
    ws['A1'].font = f_titulo; ws['A1'].fill = fundo_escuro; ws['A1'].alignment = Alignment(horizontal="center", vertical="center")
    
    ws.merge_cells('A2:D2'); ws['A2'] = f"Processo: {processo}"
    ws['A2'].alignment = Alignment(horizontal="center"); ws['A2'].font = Font(name="Arial", size=10, italic=True)
    ws.append([]) 
    
    cabs = ['Descrição da Verba (Pedidos)', 'Risco Atualizado (O que o autor pediu)', 'Condenação Atualizada (O que o autor levou)', 'Economia Gerada (Proveito do Cliente)']
    for col, texto in enumerate(cabs, 1):
        ws.cell(row=4, column=col, value=texto).font = f_negrito
        ws.cell(row=4, column=col).fill = fundo_cinza
        ws.cell(row=4, column=col).border = borda
        ws.cell(row=4, column=col).alignment = Alignment(horizontal="center", vertical="center")
        
    linha = 5
    soma_risco = soma_condenacao = soma_proveito = 0.0
    for _, r in df_exito.iterrows():
        ws.cell(row=linha, column=1, value=r['Descrição']).border = borda
        ws.cell(row=linha, column=2, value=r['Risco Atual']).number_format = moeda; ws.cell(row=linha, column=2).border = borda
        ws.cell(row=linha, column=3, value=r['Valor Atualizado']).number_format = moeda; ws.cell(row=linha, column=3).border = borda
        ws.cell(row=linha, column=4, value=r['Proveito']).number_format = moeda; ws.cell(row=linha, column=4).border = borda
        ws.cell(row=linha, column=4).font = f_sucesso; ws.cell(row=linha, column=4).fill = fundo_verde
        soma_risco += r['Risco Atual']; soma_condenacao += r['Valor Atualizado']; soma_proveito += r['Proveito']
        linha += 1
        
    ws.append([])
    linha += 1
    ws.cell(row=linha, column=1, value="TOTAIS GERAIS:").font = Font(name="Arial", size=12, bold=True)
    ws.cell(row=linha, column=1).alignment = Alignment(horizontal="right")
    ws.cell(row=linha, column=2, value=soma_risco).number_format = moeda; ws.cell(row=linha, column=2).font = f_negrito
    ws.cell(row=linha, column=3, value=soma_condenacao).number_format = moeda; ws.cell(row=linha, column=3).font = f_negrito
    ws.cell(row=linha, column=4, value=soma_proveito).number_format = moeda; ws.cell(row=linha, column=4).font = f_sucesso; ws.cell(row=linha, column=4).fill = fundo_cinza
    for c in range(1, 5): ws.cell(row=linha, column=c).border = borda

    ws.column_dimensions['A'].width = 35; ws.column_dimensions['B'].width = 35
    ws.column_dimensions['C'].width = 35; ws.column_dimensions['D'].width = 35
    
    ws.print_area = f'A1:D{linha}'; ws.page_setup.fitToWidth = 1; ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    
    nome_base = arquivo_saida_base.name.replace('Laudo_', 'Relatorio_Exito_Detalhado_')
    if 'Relatorio_Exito_' not in nome_base: nome_base = f"Relatorio_Exito_Detalhado_{arquivo_saida_base.name}"
    
    path_final = arquivo_saida_base.parent / nome_base
    if path_final.exists():
        pasta, nome_raiz, ext, contador = path_final.parent, path_final.stem, path_final.suffix, 1
        while True:
            novo_caminho = pasta / f"{nome_raiz} ({contador}){ext}"
            if not novo_caminho.exists(): path_final = novo_caminho; break
            contador += 1
            
    wb.save(str(path_final))
    logging.info(f"Relatório de Êxito Cliente gerado com sucesso: {path_final.name}")
    converter_para_pdf(path_final)

class NashGUI:
    pass 

if __name__ == "__main__":
    if len(sys.argv) > 3:
        arquivo_entrada = Path(sys.argv[1])
        arquivo_saida = Path(sys.argv[2])
        try:
            logging.info(f"Modo Backend ativado para {arquivo_entrada.name}")
            executar_nash(arquivo_entrada, arquivo_saida)
            logging.info("Cálculo concluído com sucesso no backend.")
            print("SUCESSO") 
            sys.exit(0)
        except Exception as e:
            tb_str = traceback.format_exc()
            logging.error(f"Erro fatal no backend:\n{tb_str}")
            print(f"ERRO: {str(e)}", file=sys.stderr)
            sys.exit(1)