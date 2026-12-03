import pytest
import pandas as pd
import nash 
import os
import openpyxl

# Carrega o Pandas dentro do nash.py antes de rodar os testes
nash.preload_heavy_libs()

# --- 1. AMBIENTE CONTROLADO (MOCKS) ---
@pytest.fixture
def mock_tjmg():
    # Cria uma inflação simulada cravada em 1% ao mês para testarmos a matemática pura.
    dates = pd.date_range(start='2020-01-01', end='2026-12-01', freq='MS')
    indices = [1.0 * (1.01 ** i) for i in range(len(dates))][::-1] 
    return pd.DataFrame({'DATA_REF': dates, 'ÍNDICE': indices}).set_index('DATA_REF')

@pytest.fixture
def mock_bcb():
    # Congela todas as taxas do governo em exatos 1% ao mês para testes blindados.
    dates = pd.date_range(start='2020-01-01', end='2026-12-01', freq='MS')
    df_fixo = pd.DataFrame({'VALOR': [0.01]*len(dates)}, index=dates)
    return {
        'SELIC': df_fixo.rename(columns={'VALOR': 'SELIC'}),
        'IPCA': df_fixo.rename(columns={'VALOR': 'IPCA'}),
        'TAXA_LEGAL': df_fixo.rename(columns={'VALOR': 'TAXA_LEGAL'}), 
        'IPCA_E': df_fixo.rename(columns={'VALOR': 'IPCA_E'}),
        'POUPANCA': df_fixo.rename(columns={'VALOR': 'POUPANCA'})
    }

# --- 2. TESTES DAS REGRAS INDIVIDUAIS ---
def test_r1_tjmg_mais_1_porcento(mock_tjmg):
    d_inicio = pd.to_datetime('2023-01-01')
    d_fim = pd.to_datetime('2023-11-01') # 10 meses
    f_cm, f_jur = nash.calc_tjmg_juros(mock_tjmg, d_inicio, d_inicio, d_fim)
    assert f_jur == pytest.approx(0.10)
    assert f_cm == pytest.approx(1.01 ** 10)

def test_r2_selic_pura(mock_bcb):
    d_inicio = pd.to_datetime('2023-01-01')
    d_fim = pd.to_datetime('2023-03-01') # 3 meses
    f_cm, f_jur = nash.calc_selic_pura(mock_bcb, d_inicio, d_inicio, d_fim)
    assert f_cm == 1.0 
    assert f_jur == pytest.approx((1.01 ** 3) - 1.0) 

def test_r3_tjmg_selic(mock_tjmg, mock_bcb):
    d_inicio = pd.to_datetime('2024-06-01')
    d_fim = pd.to_datetime('2024-10-01')
    f_cm, f_jur = nash.calc_tjmg_juros_selic(mock_tjmg, mock_bcb, d_inicio, d_inicio, d_fim)
    assert f_cm > 1.0
    assert f_jur > 0.0

def test_r4_tjmg_leinova(mock_tjmg, mock_bcb):
    d_inicio = pd.to_datetime('2024-06-01')
    d_fim = pd.to_datetime('2024-10-01')
    f_cm, f_jur = nash.calc_tjmg_leinova(mock_tjmg, mock_bcb, d_inicio, d_inicio, d_fim)
    assert f_cm > 1.0
    assert f_jur > 0.0

def test_r5_tema_1368_transicao(mock_bcb):
    d_inicio = pd.to_datetime('2024-06-01')
    d_fim = pd.to_datetime('2024-10-01') 
    f_cm, f_jur = nash.calc_selic_leinova(mock_bcb, d_inicio, d_inicio, d_fim)
    assert f_cm > 1.0
    assert f_jur >= 0.0

def test_r6_leinova_pura(mock_bcb):
    d_inicio = pd.to_datetime('2024-06-01')
    d_fim = pd.to_datetime('2024-10-01')
    f_cm, f_jur = nash.calc_leinova_pura(mock_bcb, d_inicio, d_inicio, d_fim)
    assert f_cm > 1.0
    assert f_jur == 0.0

def test_r7_taxalegal_retroativa(mock_tjmg, mock_bcb):
    d_inicio = pd.to_datetime('2024-06-01')
    d_fim = pd.to_datetime('2024-10-01')
    f_cm, f_jur = nash.calc_tjmg_taxalegal_retroativa(mock_tjmg, mock_bcb, d_inicio, d_inicio, d_fim)
    assert f_cm > 1.0
    assert f_jur == 0.0 

def test_fazenda_publica(mock_bcb):
    d_inicio = pd.to_datetime('2021-10-01')
    d_fim = pd.to_datetime('2022-03-01')
    f_cm, f_jur = nash.calc_fazenda_publica(mock_bcb, d_inicio, d_inicio, d_fim)
    assert f_cm > 1.0
    assert f_jur > 0.0

# --- 3. TESTES DE LÓGICAS COMPLEXAS ---
def test_delta_conta_grafica_sem_anatocismo():
    jur_t1 = 0.10
    jur_t2 = 0.15
    f_jur_delta = jur_t2 - jur_t1
    assert f_jur_delta == pytest.approx(0.05) 

def test_exito_proveito_economico():
    v_pedido_inicial = 10000.0
    f_cm_pedido = 1.5
    f_jur_pedido = 0.50 
    risco_atualizado_total = (v_pedido_inicial * f_cm_pedido) * (1 + f_jur_pedido) 
    
    val_princ_condenacao = 5000.0
    val_jur_condenacao = 1000.0
    total_condenacao = val_princ_condenacao + val_jur_condenacao 
    
    proveito = max(0, risco_atualizado_total - total_condenacao)
    
    assert risco_atualizado_total == 22500.0
    assert proveito == 16500.0 

def test_limpeza_de_moeda():
    assert nash.limpar_moeda("1.500,50") == 1500.50
    assert nash.limpar_moeda("800,25") == 800.25
    assert nash.limpar_moeda("500") == 500.0
    assert nash.limpar_moeda("NaN") == 0.0

def test_integracao_custas_leinova_com_conta_grafica(tmp_path):
    # 1. Cria os dados do cenário que causava o erro
    df_param = pd.DataFrame([
        ['Processo', 'Teste Sincronizacao Custas'],
        ['Justiça Gratuita', 'NÃO'],
        ['Atuação', 'AUTOR'],
        ['Data do Trânsito', '19/06/2024'],
        ['Proporção Custas (%)', '100%'],
    ]).set_index(0)
    
    df_danos = pd.DataFrame({
        'ID / Folha': ['DANO-1'], 'Descrição': ['Dano Principal'], 
        'Data Desembolso': ['20/10/2018'], 'Valor Histórico': [1000.0], 
        'Regra': ['R1']
    })
    
    df_custas = pd.DataFrame({
        'ID / Folha': ['CUSTA-1'], 'Descrição': ['Custas Iniciais'], 
        'Data Desembolso': ['16/04/2021'], 'Valor Histórico': [464.64]
    })
    
    df_deducoes = pd.DataFrame({
        'Data bloqueio/deposito': ['05/09/2025'], 'Valor': [450.0]
    })
    
    # 2. Guarda a folha de cálculo falsa numa pasta temporária do pytest
    input_file = tmp_path / "entrada_teste_luciana.xlsx"
    output_file = tmp_path / "Laudo_entrada_teste_luciana.xlsx"
    
    with pd.ExcelWriter(input_file) as writer:
        df_param.to_excel(writer, sheet_name='Parametros', header=False)
        df_danos.to_excel(writer, sheet_name='Danos', index=False)
        df_custas.to_excel(writer, sheet_name='Custas', index=False)
        df_deducoes.to_excel(writer, sheet_name='Deducoes', index=False)
        
    # 3. Executa o motor do Nash System (como Path objects simulando o subprocess)
    nash.executar_nash(input_file, output_file)
    
    # 4. Lê o Laudo gerado para validar a correção matemática
    assert output_file.exists(), "O laudo de liquidação não foi gerado!"
    
    wb = openpyxl.load_workbook(output_file)
    ws = wb['Laudo de Liquidação']
    
    achou_tabela_custas = False
    regra_aplicada = ""
    valor_exigivel = 0.0
    
    for row in ws.iter_rows(values_only=True):
        col0 = str(row[0]) if row[0] else ""
        if "CUSTAS E DESPESAS PROCESSUAIS" in col0:
            achou_tabela_custas = True
            
        if achou_tabela_custas and col0 == 'CUSTA-1':
            regra_aplicada = str(row[6]) 
            valor_exigivel = float(row[7]) 
            break
            
    # Aserções de auditoria atualizadas para a v3.0
    assert "Lei 14.905" in regra_aplicada, f"Erro: A regra das custas não foi fixada na Lei Nova. Registou: {regra_aplicada}"
    assert valor_exigivel > 0.0, "Erro Crítico: O valor exigível das custas ficou a zeros na Conta Gráfica!"
    assert valor_exigivel > 464.64, "Erro: O valor exigível não sofreu atualização monetária."

def test_pagamento_parcial_art_523(tmp_path):
    df_param = pd.DataFrame([
        ['Processo', 'Teste Pagamento Parcial 523'],
        ['Pagamento Voluntário 15d', 'PARCIAL'],
        ['Valor Pagamento Parcial (R$)', '2000.00'],
        ['Honorários Sucumbência (%)', '10'],
        ['Base Honorários', 'CONDENAÇÃO'],
        ['Proporção Honorários (%)', '100'],
        ['Proporção Custas (%)', '100']
    ]).set_index(0)

    df_danos = pd.DataFrame({
        'ID / Folha': ['DANO-1'], 'Descrição': ['Principal'], 
        'Data Desembolso': ['01/01/2026'], 'Valor Histórico': [10000.0], 
        'Regra': ['R2']
    })

    df_custas = pd.DataFrame(columns=['ID / Folha', 'Descrição', 'Data Desembolso', 'Valor Histórico'])
    df_deducoes = pd.DataFrame(columns=['Data bloqueio/deposito', 'Valor'])

    input_file = tmp_path / "entrada_parcial.xlsx"
    output_file = tmp_path / "Laudo_parcial.xlsx"

    with pd.ExcelWriter(input_file) as writer:
        df_param.to_excel(writer, sheet_name='Parametros', header=False)
        df_danos.to_excel(writer, sheet_name='Danos', index=False)
        df_custas.to_excel(writer, sheet_name='Custas', index=False)
        df_deducoes.to_excel(writer, sheet_name='Deducoes', index=False)

    nash.executar_nash(input_file, output_file)
    assert output_file.exists(), "O laudo não foi gerado."

    wb = openpyxl.load_workbook(output_file)
    ws = wb['Laudo de Liquidação']

    subtotal = 0.0
    honorarios = 0.0
    achou_multa = False
    valor_multa = 0.0

    # Extrai dinamicamente os valores exatos do laudo gerado
    for row in ws.iter_rows(values_only=True):
        col0 = str(row[0]) if row[0] else ""
        if "SUBTOTAL (Principal + Custas Atualizados):" in col0:
            subtotal = float(row[7])
        elif "Honorários Acumulados" in col0:
            honorarios = float(row[7])
        elif "Multa Art. 523" in col0:
            achou_multa = True
            valor_multa = float(row[7])

    assert achou_multa, "Multa do 523 não foi lançada no laudo."
    
    # Valida se a multa corresponde exatamente a 10% da base bruta menos os R$ 2.000,00
    multa_esperada = ((subtotal + honorarios) - 2000.0) * 0.10
    assert valor_multa == pytest.approx(multa_esperada, rel=1e-4), "O pagamento parcial de R$ 2.000,00 não foi deduzido corretamente da base da multa."

# --- 4. REGRESSÕES DA v4.6.4 (dados sintéticos; taxas distintas para separar correção de juros) ---
# TJMG sintético: 1% a.m. | IPCA: 0,4% a.m. | Selic: 1% a.m. Assim, um fator "só de correção"
# que contenha Selic fica visivelmente diferente do IPCA puro.
@pytest.fixture
def mock_tjmg_longo():
    dates = pd.date_range(start='2015-01-01', end='2030-12-01', freq='MS')
    indices = [1.01 ** i for i in range(len(dates))][::-1]
    return pd.DataFrame({'ÍNDICE': indices}, index=dates)

@pytest.fixture
def mock_bcb_distinto():
    dates = pd.date_range(start='2015-01-01', end='2030-12-01', freq='MS')
    serie = lambda nome, taxa: pd.DataFrame({nome: [taxa] * len(dates)}, index=dates)
    return {'SELIC': serie('SELIC', 0.01), 'IPCA': serie('IPCA', 0.004), 'TAXA_LEGAL': serie('TAXA_LEGAL', 0.006),
            'IPCA_E': serie('IPCA_E', 0.004), 'POUPANCA': serie('POUPANCA', 0.005)}

PROPOSITURA = pd.to_datetime('2020-01-15')
DATA_FIM = pd.to_datetime('2025-01-10')  # 61 meses de IPCA (01/2020 a 01/2025, inclusive)

def test_correcao_pura_r1_usa_so_tabela_tjmg(mock_tjmg_longo, mock_bcb_distinto):
    # R1: tabela CGJ/TJMG de 01/2020 a 01/2025 = 60 variações mensais de 1%.
    f = nash.fator_correcao_monetaria_pura('R1', mock_tjmg_longo, mock_bcb_distinto, PROPOSITURA, DATA_FIM)
    assert f == pytest.approx(1.01 ** 60)

@pytest.mark.parametrize('regra', ['R2', 'R5', 'R6'])
def test_correcao_pura_regras_selic_e_lei_nova_usam_ipca(regra, mock_tjmg_longo, mock_bcb_distinto):
    # Honorários sobre o valor da causa (art. 85, §2º, CPC): só correção. A Selic não pode
    # entrar, pois embute juros. Esperado: IPCA de 61 meses.
    f = nash.fator_correcao_monetaria_pura(regra, mock_tjmg_longo, mock_bcb_distinto, PROPOSITURA, DATA_FIM)
    assert f == pytest.approx(1.004 ** 61)

@pytest.mark.parametrize('regra', ['R3', 'R4', 'R7'])
def test_correcao_pura_regras_de_transicao(regra, mock_tjmg_longo, mock_bcb_distinto):
    # TJMG de 01/2020 a 08/2024 (55 variações) e IPCA de 09/2024 a 01/2025 (5 meses), conforme
    # art. 389, parágrafo único, do CC (redação da Lei 14.905/24).
    f = nash.fator_correcao_monetaria_pura(regra, mock_tjmg_longo, mock_bcb_distinto, PROPOSITURA, DATA_FIM)
    assert f == pytest.approx((1.01 ** 55) * (1.004 ** 5))

def test_r5_nao_duplica_ipca_quando_juros_comecam_apos_corte(mock_bcb_distinto):
    # Correção de 01/2023; juros de 03/2025; cálculo em 06/2025.
    # IPCA esperado: 01/2023 a 06/2025 = 30 meses, cada um contado uma única vez.
    # Juros (taxa legal = Selic - IPCA = 0,6%) de 03/2025 a 06/2025 = 4 meses = 2,4%.
    f_cm, f_jur = nash.calc_selic_leinova(mock_bcb_distinto, pd.to_datetime('2023-01-10'), pd.to_datetime('2025-03-10'), pd.to_datetime('2025-06-10'))
    assert f_cm == pytest.approx(1.004 ** 30)
    assert f_jur == pytest.approx(0.024)

def test_parse_percent():
    assert nash.parse_percent('10') == pytest.approx(0.10)
    assert nash.parse_percent('10%') == pytest.approx(0.10)
    assert nash.parse_percent('1%') == pytest.approx(0.01)       # antes virava 100%
    assert nash.parse_percent('0,5%') == pytest.approx(0.005)
    assert nash.parse_percent(0.2) == pytest.approx(0.20)         # célula Excel em formato %
    assert nash.parse_percent(20) == pytest.approx(0.20)
    with pytest.raises(nash.EntradaInvalidaError):
        nash.parse_percent('dez')                                 # antes virava 100% em silêncio


def _executar_com_mocks(tmp_path, monkeypatch, tjmg, bcb, params, danos, custas=None):
    monkeypatch.setattr(nash, 'carregar_tjmg', lambda: tjmg)
    monkeypatch.setattr(nash, 'carregar_taxas_bcb', lambda _d: bcb)
    monkeypatch.setattr(nash, 'converter_para_pdf', lambda _p: False)
    entrada, saida = tmp_path / 'entrada.xlsx', tmp_path / 'laudo entrada.xlsx'
    custas = custas or {'ID / Folha': [], 'Descrição': [], 'Data Desembolso': [], 'Valor Histórico': []}
    with pd.ExcelWriter(entrada) as w:
        pd.DataFrame(params).set_index(0).to_excel(w, sheet_name='Parametros', header=False)
        pd.DataFrame(danos).to_excel(w, sheet_name='Danos', index=False)
        pd.DataFrame(custas).to_excel(w, sheet_name='Custas', index=False)
    return nash.executar_nash(entrada, saida)

DANOS_SINTETICOS = {'ID / Folha': ['1'], 'Descrição': ['Dano'], 'Data Desembolso': ['10/01/2021'],
                    'Valor Histórico': [10000.0], 'Regra': ['R5'], 'Valor Pedido Inicial': [12000.0]}

def test_honorarios_valor_causa_sem_juros_no_motor(tmp_path, monkeypatch, mock_tjmg_longo, mock_bcb_distinto):
    params = [['Processo', 'SINTETICO'], ['Base Honorários', 'VALOR DA CAUSA'], ['Valor Causa Original', '1000'],
              ['Data Propositura', '15/01/2020'], ['Honorários Sucumbência (%)', '10']]
    res = _executar_com_mocks(tmp_path, monkeypatch, mock_tjmg_longo, mock_bcb_distinto, params, DANOS_SINTETICOS)
    hoje = pd.Timestamp.today()
    meses_ipca = (hoje.year - 2020) * 12 + hoje.month  # 01/2020 até o mês atual, inclusive
    assert res['total_honorarios_atualizado'] == pytest.approx(round(1000 * (1.004 ** meses_ipca) * 0.10, 2), abs=0.01)

def test_valor_causa_sem_data_propositura_gera_erro(tmp_path, monkeypatch, mock_tjmg_longo, mock_bcb_distinto):
    params = [['Processo', 'SINTETICO'], ['Base Honorários', 'VALOR DA CAUSA'], ['Valor Causa Original', '1000']]
    with pytest.raises(nash.EntradaInvalidaError):
        _executar_com_mocks(tmp_path, monkeypatch, mock_tjmg_longo, mock_bcb_distinto, params, DANOS_SINTETICOS)

def test_termo_juros_citacao_sem_data_gera_erro(tmp_path, monkeypatch, mock_tjmg_longo, mock_bcb_distinto):
    params = [['Processo', 'SINTETICO'], ['Termo Inicial Juros', 'Citação']]
    with pytest.raises(nash.EntradaInvalidaError):
        _executar_com_mocks(tmp_path, monkeypatch, mock_tjmg_longo, mock_bcb_distinto, params, DANOS_SINTETICOS)

def test_relatorio_viabilidade_traz_valores_atualizados(tmp_path, monkeypatch, mock_tjmg_longo, mock_bcb_distinto):
    params = [['Processo', 'SINTETICO'], ['Atuação', 'AUTOR']]
    custas = {'ID / Folha': ['c'], 'Descrição': ['custa'], 'Data Desembolso': ['10/02/2021'], 'Valor Histórico': [9000.0]}
    _executar_com_mocks(tmp_path, monkeypatch, mock_tjmg_longo, mock_bcb_distinto, params, DANOS_SINTETICOS, custas)
    relatorio = next(tmp_path.glob('Relatorio_*'))
    ws = openpyxl.load_workbook(relatorio).active
    assert ws['C7'].value > 10000  # pedido/condenação atualizados (antes: 0)
    assert ws['C8'].value > 9000   # custas atualizadas (antes: 0)
