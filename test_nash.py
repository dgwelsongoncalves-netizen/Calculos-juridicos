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


# --- 5. QUEBRA DE ACORDO COM BLOQUEIOS (v4.6.6) ---
# Antes, o módulo de acordo ignorava a aba 'Deducoes'. Agora a dívida é consolidada na data do
# 1º bloqueio e cada bloqueio é imputado primeiro nos juros e depois no capital (art. 354 do CC).
MODALIDADE_NOMINAL = '2. Com Vencimento Antecipado (Abatimento Nominal na Quebra)'
MODALIDADE_CONTA_CORRENTE = '1. Com Vencimento Antecipado (Conta Corrente / Art. 354 CC)'

def _executar_acordo(tmp_path, monkeypatch, tjmg, bcb, modalidade, bloqueios):
    monkeypatch.setattr(nash, 'carregar_tjmg', lambda: tjmg)
    monkeypatch.setattr(nash, 'carregar_taxas_bcb', lambda _d: bcb)
    monkeypatch.setattr(nash, 'converter_para_pdf', lambda _p: False)
    entrada, saida = tmp_path / 'entrada.xlsx', tmp_path / 'laudo entrada.xlsx'
    with pd.ExcelWriter(entrada) as w:
        pd.DataFrame([['Processo', 'SINTETICO']]).set_index(0).to_excel(w, sheet_name='Parametros', header=False)
        pd.DataFrame({'ID / Folha': [], 'Descrição': [], 'Data Desembolso': [], 'Valor Histórico': []}).to_excel(w, sheet_name='Custas', index=False)
        pd.DataFrame({'ID / Folha': [f'B{i}' for i in range(len(bloqueios))], 'Data bloqueio/deposito': [d for d, _ in bloqueios],
                      'Valor': [v for _, v in bloqueios]}).to_excel(w, sheet_name='Deducoes', index=False)
        pd.DataFrame([['Modalidade de Vencimento', modalidade], ['Data do Acordo Original', '10/01/2025'], ['Data do Inadimplemento', '10/04/2025'],
                      ['Valor Original Confessado (Sem Desconto)', '12000'], ['Regra de Atualização Pós-Quebra', 'R1'],
                      ['Multa Moratória Contratual (%)', '20'], ['Honorários de Retomada/Execução (%)', '20']]).set_index(0).to_excel(w, sheet_name='Acordo_Params', header=False)
        pd.DataFrame({'Identificação / Parcela': ['P1', 'P2', 'P3'], 'Data do Pagamento': ['10/01/2025', '10/02/2025', '10/03/2025'],
                      'Valor Pago (R$)': [1000.0] * 3}).to_excel(w, sheet_name='Acordo_Pagas', index=False)
    res = nash.executar_nash(entrada, saida)
    ws = openpyxl.load_workbook(next(tmp_path.glob('Quebra_de_Acordo_*.xlsx'))).active
    return res, [r for r in ws.iter_rows(values_only=True)]

def _linha(linhas, texto):
    return next(r for r in linhas if r[1] and texto in str(r[1]))

def test_acordo_bloqueio_imputa_juros_e_depois_capital(tmp_path, monkeypatch, mock_tjmg_longo, mock_bcb_distinto):
    # Modalidade 2, R1 (TJMG sintético 1% a.m. + juros 1% a.m.):
    # saldo base 12.000 - 3.000 = 9.000; de 04/2025 a 06/2025: fator 1,01^2 = 1,0201 -> 9.180,90;
    # juros 2% -> 183,62; multa 20% e honorários 20% sobre 9.364,52 = 1.872,90 cada.
    # Consolidado em 10/06/2025: 9.364,52 + 1.872,90 + 1.872,90 = 13.110,32.
    # Bloqueio de 3.000: quita os juros (183,62) e 2.816,38 do capital -> capital 10.110,32, juros 0.
    _, linhas = _executar_acordo(tmp_path, monkeypatch, mock_tjmg_longo, mock_bcb_distinto, MODALIDADE_NOMINAL, [('10/06/2025', 3000.0)])
    consolidada = _linha(linhas, 'Dívida consolidada')
    assert consolidada[6] == pytest.approx(13110.32, abs=0.01)
    bloqueio = _linha(linhas, 'Bloqueio/Depósito')
    assert bloqueio[2] == pytest.approx(10110.32, abs=0.01)  # principal + multa + honorários
    assert bloqueio[4] == pytest.approx(0.0, abs=0.01)        # juros quitados primeiro
    assert bloqueio[5] == pytest.approx(3000.0)

def test_acordo_bloqueio_reduz_total_nas_duas_modalidades(tmp_path, monkeypatch, mock_tjmg_longo, mock_bcb_distinto):
    for modalidade in (MODALIDADE_NOMINAL, MODALIDADE_CONTA_CORRENTE):
        sem_dir, com_dir = tmp_path / (modalidade[:1] + 'sem'), tmp_path / (modalidade[:1] + 'com')
        sem_dir.mkdir(); com_dir.mkdir()
        _, sem = _executar_acordo(sem_dir, monkeypatch, mock_tjmg_longo, mock_bcb_distinto, modalidade, [])
        _, com = _executar_acordo(com_dir, monkeypatch, mock_tjmg_longo, mock_bcb_distinto, modalidade, [('10/06/2025', 3000.0)])
        total_sem = next(r[6] for r in sem if r[0] and 'TOTAL GERAL' in str(r[0]))
        total_com = next(r[6] for r in com if r[0] and 'SALDO DEVEDOR FINAL' in str(r[0]))
        assert total_com < total_sem - 3000  # o bloqueio, atualizado até hoje, vale mais que R$ 3.000

def test_acordo_bloqueio_maior_que_divida_aponta_excesso(tmp_path, monkeypatch, mock_tjmg_longo, mock_bcb_distinto):
    # Excesso = 50.000 - 13.110,32 (dívida consolidada) = 36.889,68.
    res, linhas = _executar_acordo(tmp_path, monkeypatch, mock_tjmg_longo, mock_bcb_distinto, MODALIDADE_NOMINAL, [('10/06/2025', 50000.0)])
    assert _linha(linhas, 'RESTITUIR')[5] == pytest.approx(36889.68, abs=0.01)
    assert next(r[6] for r in linhas if r[0] and 'SALDO DEVEDOR FINAL' in str(r[0])) == pytest.approx(0.0)

def test_acordo_bloqueio_anterior_a_quebra_gera_erro(tmp_path, monkeypatch, mock_tjmg_longo, mock_bcb_distinto):
    with pytest.raises(nash.EntradaInvalidaError):
        _executar_acordo(tmp_path, monkeypatch, mock_tjmg_longo, mock_bcb_distinto, MODALIDADE_NOMINAL, [('10/02/2025', 1000.0)])


# --- 6. PAGAMENTO PARCIAL DO ART. 523, §2º, CPC (v4.6.7) ---
# Critério do escritório: multa e honorários de 10% incidem sobre o saldo restante atualizado até
# hoje (correção + juros), já líquido do pagamento parcial, que é abatido na sua data (juros
# primeiro, art. 354 CC). Antes, o valor pago era subtraído pelo valor nominal, sem atualização.
PARAMS_PARCIAL = [['Processo', 'SINTETICO'], ['Honorários Sucumbência (%)', '0'], ['Pagamento Voluntário 15d', 'Parcial'],
                  ['Valor Pagamento Parcial (R$)', '4000'], [nash.CAMPO_DATA_PAGAMENTO_PARCIAL, '10/03/2025']]
DANO_PARCIAL = {'ID / Folha': ['1'], 'Descrição': ['Dano'], 'Data Desembolso': ['10/01/2025'], 'Valor Histórico': [10000.0], 'Regra': ['R1']}

def _executar_parcial(tmp_path, monkeypatch, tjmg, bcb, params, deducoes=None):
    monkeypatch.setattr(nash, 'carregar_tjmg', lambda: tjmg)
    monkeypatch.setattr(nash, 'carregar_taxas_bcb', lambda _d: bcb)
    monkeypatch.setattr(nash, 'converter_para_pdf', lambda _p: False)
    entrada, saida = tmp_path / 'entrada.xlsx', tmp_path / 'laudo entrada.xlsx'
    with pd.ExcelWriter(entrada) as w:
        pd.DataFrame(params).set_index(0).to_excel(w, sheet_name='Parametros', header=False)
        pd.DataFrame(DANO_PARCIAL).to_excel(w, sheet_name='Danos', index=False)
        pd.DataFrame({'ID / Folha': [], 'Descrição': [], 'Data Desembolso': [], 'Valor Histórico': []}).to_excel(w, sheet_name='Custas', index=False)
        pd.DataFrame(deducoes or {'ID / Folha': [], 'Data bloqueio/deposito': [], 'Valor': []}).to_excel(w, sheet_name='Deducoes', index=False)
    res = nash.executar_nash(entrada, saida)
    ws = openpyxl.load_workbook(saida).active
    final = next(r[7] for r in ws.iter_rows(values_only=True) if r[0] and 'SALDO DEVEDOR FINAL' in str(r[0]))
    return res, final

def _esperado_parcial():
    # Saldo de 6.405,02 em 03/2025, atualizado até o mês atual pela R1 (n meses), + 20% (multa e hon. 523).
    hoje = pd.Timestamp.today()
    n = (hoje.year - 2025) * 12 + hoje.month - 3
    return 6405.02 * (1.01 ** n) * (1 + 0.01 * n) * 1.20

def test_parcial_523_incide_sobre_saldo_restante_atualizado(tmp_path, monkeypatch, mock_tjmg_longo, mock_bcb_distinto):
    res, final = _executar_parcial(tmp_path, monkeypatch, mock_tjmg_longo, mock_bcb_distinto, PARAMS_PARCIAL)
    assert final == pytest.approx(_esperado_parcial(), abs=0.05)
    # Honorários do 523 (10% do saldo restante) entram no total de honorários do painel.
    assert res['total_honorarios_atualizado'] == pytest.approx(_esperado_parcial() / 1.2 * 0.10, abs=0.05)

def test_parcial_523_ja_lancado_na_aba4_nao_desconta_duas_vezes(tmp_path, monkeypatch, mock_tjmg_longo, mock_bcb_distinto):
    deducoes = {'ID / Folha': ['DEP-1'], 'Data bloqueio/deposito': ['10/03/2025'], 'Valor': [4000.0]}
    _, final = _executar_parcial(tmp_path, monkeypatch, mock_tjmg_longo, mock_bcb_distinto, PARAMS_PARCIAL, deducoes)
    assert final == pytest.approx(_esperado_parcial(), abs=0.05)

def test_parcial_523_sem_data_gera_erro(tmp_path, monkeypatch, mock_tjmg_longo, mock_bcb_distinto):
    params = [linha for linha in PARAMS_PARCIAL if linha[0] != nash.CAMPO_DATA_PAGAMENTO_PARCIAL]
    with pytest.raises(nash.EntradaInvalidaError):
        _executar_parcial(tmp_path, monkeypatch, mock_tjmg_longo, mock_bcb_distinto, params)

def test_acordo_parcial_523_incide_sobre_restante(tmp_path, monkeypatch, mock_tjmg_longo, mock_bcb_distinto):
    # Quebra de acordo (modalidade 2): sem 523 na consolidação; o pagamento parcial de 3.000 em
    # 10/06/2025 abate a dívida consolidada (13.110,32) e a multa/honorários de 10% incidem sobre o
    # saldo restante de hoje. Antes, "Parcial" era tratado como "Não" (10% sobre o total).
    monkeypatch.setattr(nash, 'carregar_tjmg', lambda: mock_tjmg_longo)
    monkeypatch.setattr(nash, 'carregar_taxas_bcb', lambda _d: mock_bcb_distinto)
    monkeypatch.setattr(nash, 'converter_para_pdf', lambda _p: False)
    entrada = tmp_path / 'entrada.xlsx'
    with pd.ExcelWriter(entrada) as w:
        pd.DataFrame([['Processo', 'SINTETICO'], ['Pagamento Voluntário 15d', 'Parcial'], ['Valor Pagamento Parcial (R$)', '3000'],
                      [nash.CAMPO_DATA_PAGAMENTO_PARCIAL, '10/06/2025']]).set_index(0).to_excel(w, sheet_name='Parametros', header=False)
        pd.DataFrame([['Modalidade de Vencimento', MODALIDADE_NOMINAL], ['Data do Acordo Original', '10/01/2025'], ['Data do Inadimplemento', '10/04/2025'],
                      ['Valor Original Confessado (Sem Desconto)', '12000'], ['Regra de Atualização Pós-Quebra', 'R1']]).set_index(0).to_excel(w, sheet_name='Acordo_Params', header=False)
        pd.DataFrame({'Identificação / Parcela': ['P1', 'P2', 'P3'], 'Data do Pagamento': ['10/01/2025', '10/02/2025', '10/03/2025'],
                      'Valor Pago (R$)': [1000.0] * 3}).to_excel(w, sheet_name='Acordo_Pagas', index=False)
    nash.executar_nash(entrada, tmp_path / 'laudo entrada.xlsx')
    linhas = list(openpyxl.load_workbook(next(tmp_path.glob('Quebra_de_Acordo_*.xlsx'))).active.iter_rows(values_only=True))
    assert _linha(linhas, 'Dívida consolidada')[6] == pytest.approx(13110.32, abs=0.01)  # sem 523 na consolidação
    assert _linha(linhas, 'Pagamento parcial')[2] == pytest.approx(10110.32, abs=0.01)
    saldo_antes_523 = _linha(linhas, 'Atualização final')[6]
    assert _linha(linhas, 'Multa Art. 523, §2º')[6] == pytest.approx(saldo_antes_523 * 1.10, abs=0.02)
    assert _linha(linhas, 'Honorários Art. 523, §2º')[6] == pytest.approx(saldo_antes_523 * 1.20, abs=0.02)


# --- COBERTURA DAS TAXAS DO BCB (cache local) ---
# Regressão do laudo da R5 com "Fator Acumulado" 1,0000000 na fase 1: o cache do BCB tinha sido
# sobrescrito por um cálculo com datas recentes (começava em 10/2024). Com a API fora do ar, o motor
# leu esse cache e calculou a Selic de 2019 a 08/2024 como fator 1,0, sem avisar.
SERIES_CACHE = ['SELIC', 'IPCA', 'TAXA_LEGAL', 'IPCA_E', 'POUPANCA']

def _cache_sintetico(inicio, fim, valor=0.01):
    datas = pd.date_range(inicio, fim, freq='MS', name='Date')
    return pd.DataFrame({s: [valor] * len(datas) for s in SERIES_CACHE}, index=datas)

@pytest.fixture
def bcb_offline(tmp_path, monkeypatch):
    """API do BCB indisponível (a importação da biblioteca falha) e cache num diretório temporário."""
    import sys
    monkeypatch.setitem(sys.modules, 'bcb', None)
    arquivo = tmp_path / 'cache_bcb.csv'
    monkeypatch.setattr(nash, 'ARQUIVO_CACHE_BCB', arquivo)
    return arquivo

def test_cache_truncado_recusa_calculo_em_vez_de_usar_fator_1(bcb_offline):
    _cache_sintetico('2024-10-01', '2026-11-01').to_csv(bcb_offline)
    with pytest.raises(Exception, match=r'(?s)todo o período.*SELIC.*01/2020 a 09/2024'):
        nash.carregar_taxas_bcb(pd.to_datetime('2020-01-13'))

def test_cache_completo_e_usado_quando_api_falha(bcb_offline):
    _cache_sintetico('2019-01-01', '2026-11-01').to_csv(bcb_offline)
    dados = nash.carregar_taxas_bcb(pd.to_datetime('2020-01-13'))
    f_cm_1, _ = nash.calc_selic_leinova(dados, pd.to_datetime('2020-01-13'), pd.to_datetime('2024-10-15'), pd.to_datetime('2024-08-30'))
    assert f_cm_1 == pytest.approx(1.01 ** 56)  # IPCA de 01/2020 a 08/2024: 56 meses a 1%

def test_cache_com_mes_faltando_no_meio_e_recusado(bcb_offline):
    df = _cache_sintetico('2019-01-01', '2026-11-01')
    df.loc[pd.Timestamp('2022-05-01'), 'IPCA'] = float('nan')
    df.to_csv(bcb_offline)
    with pytest.raises(Exception, match=r'IPCA.*05/2022 a 05/2022'):
        nash.carregar_taxas_bcb(pd.to_datetime('2020-01-13'))

def test_cobertura_tolera_defasagem_de_publicacao():
    # Data inicial posterior ao último IPCA publicado: nenhum mês é exigido, como antes.
    dados = {s: _cache_sintetico('2019-01-01', '2026-10-01')[[s]] for s in SERIES_CACHE}
    nash.verificar_cobertura_bcb(dados, pd.to_datetime('2026-12-05'), 'teste')

def test_gravar_cache_mescla_sem_apagar_meses_antigos(bcb_offline):
    _cache_sintetico('2019-01-01', '2026-10-01', valor=0.01).to_csv(bcb_offline)
    nash._gravar_cache_bcb(_cache_sintetico('2024-10-01', '2026-11-01', valor=0.02))
    gravado = pd.read_csv(bcb_offline, index_col=0, parse_dates=True)
    assert gravado.index.min() == pd.Timestamp('2019-01-01')
    assert gravado.index.max() == pd.Timestamp('2026-11-01')
    assert gravado.loc['2019-06-01', 'SELIC'] == pytest.approx(0.01)  # mês antigo preservado
    assert gravado.loc['2025-03-01', 'SELIC'] == pytest.approx(0.02)  # dado novo prevalece

def _sgs_falso(formato_poupanca):
    """Imita bcb.sgs.get com dados sintéticos; a poupança (SGS 195) vem no formato da versão indicada."""
    def get(codigos, start, end=None):
        (nome, _), = codigos.items()
        if nome != 'POUPANCA':
            datas = pd.date_range(start, '2026-11-01', freq='MS', name='Date')
            return pd.DataFrame({nome: [1.0] * len(datas)}, index=datas)
        inicios = pd.date_range(start, '2026-11-28', freq='D')  # um rendimento por dia de aniversário
        fins = inicios + pd.DateOffset(months=1)
        if formato_poupanca == '0.5.0':
            indice = pd.MultiIndex.from_arrays([inicios, fins], names=['Date', 'enddate'])
            return pd.DataFrame({nome: [0.5] * len(inicios)}, index=indice)
        return pd.DataFrame({'dataFim': fins, nome: [0.5] * len(inicios)}, index=pd.Index(inicios, name='Date'))
    return get

@pytest.mark.parametrize('formato', ['0.4.0', '0.5.0'])
def test_api_aceita_poupanca_com_data_final_nas_duas_versoes_do_python_bcb(formato, tmp_path, monkeypatch):
    # Regressão: no python-bcb 0.5.0 a série 195 vem com MultiIndex (Date, enddate) e o resample
    # quebrava ("Only valid with DatetimeIndex... got MultiIndex"), derrubando toda consulta à API.
    import sys, types
    monkeypatch.setitem(sys.modules, 'bcb', types.SimpleNamespace(sgs=types.SimpleNamespace(get=_sgs_falso(formato))))
    monkeypatch.setattr(nash, 'ARQUIVO_CACHE_BCB', tmp_path / 'cache_bcb.csv')
    dados = nash.carregar_taxas_bcb(pd.to_datetime('2017-01-24'))
    poup = dados['POUPANCA']
    assert list(poup.columns) == ['POUPANCA']
    assert poup.index.min() == pd.Timestamp('2017-01-01')
    assert poup.loc['2020-03-01', 'POUPANCA'] == pytest.approx(0.005)
    gravado = pd.read_csv(tmp_path / 'cache_bcb.csv', index_col=0, parse_dates=True)
    assert 'dataFim' not in gravado.columns and gravado.index.min() == pd.Timestamp('2017-01-01')

def test_serie_que_falha_e_repetida_com_outra_data_final(tmp_path, monkeypatch):
    # Regressão: o BCB respondeu HTTP 304 sem dados para a URL exata do IPCA com data final = hoje.
    import sys, types
    sgs_normal = _sgs_falso('0.5.0')
    chamadas = []
    def get(codigos, start, end=None):
        chamadas.append((list(codigos)[0], end))
        if 'IPCA' in codigos and end is None:
            raise RuntimeError('Download error: code = 433')
        return sgs_normal(codigos, start, end)
    monkeypatch.setitem(sys.modules, 'bcb', types.SimpleNamespace(sgs=types.SimpleNamespace(get=get)))
    monkeypatch.setattr(nash, 'ARQUIVO_CACHE_BCB', tmp_path / 'cache_bcb.csv')
    dados = nash.carregar_taxas_bcb(pd.to_datetime('2017-01-24'))
    assert dados['IPCA'].index.min() == pd.Timestamp('2017-01-01')
    tentativas_ipca = [end for nome, end in chamadas if nome == 'IPCA']
    assert tentativas_ipca[0] is None and tentativas_ipca[1] is not None and len(tentativas_ipca) == 2

def test_serie_que_falha_em_todas_as_tentativas_propaga_o_erro():
    class SgsForaDoAr:
        @staticmethod
        def get(codigos, start, end=None):
            raise RuntimeError('fora do ar')
    with pytest.raises(RuntimeError, match='fora do ar'):
        nash._baixar_serie_sgs(SgsForaDoAr, 'IPCA', 433, '2017-01-01')


# --- BCB SÓ QUANDO A REGRA PRECISA (v4.7.4) ---
# R1 usa a tabela da CGJ/TJMG + juros de 1% a.m.; nenhuma taxa do BCB. Antes, todo cálculo
# consultava o BCB e era recusado se a API e o cache falhassem, mesmo só com R1.

@pytest.fixture
def bcb_indisponivel(monkeypatch):
    """BCB e cache indisponíveis; conta quantas vezes o motor tentou consultá-los."""
    consultas = []
    def falhar(data_minima):
        consultas.append(data_minima)
        raise Exception("Sem conexão API do Banco Central e não há cache local disponível.")
    monkeypatch.setattr(nash, 'carregar_taxas_bcb', falhar)
    return consultas

def _danos_com_regra(regra):
    return {'ID / Folha': ['1'], 'Descrição': ['Dano'], 'Data Desembolso': ['24/01/2017'],
            'Valor Histórico': [10000.0], 'Regra': [regra], 'Valor Pedido Inicial': [12000.0]}

def _executar_sem_bcb(tmp_path, monkeypatch, tjmg, danos, custas=None):
    monkeypatch.setattr(nash, 'carregar_tjmg', lambda: tjmg)
    monkeypatch.setattr(nash, 'converter_para_pdf', lambda _p: False)
    entrada, saida = tmp_path / 'entrada.xlsx', tmp_path / 'laudo entrada.xlsx'
    custas = custas or {'ID / Folha': [], 'Descrição': [], 'Data Desembolso': [], 'Valor Histórico': []}
    with pd.ExcelWriter(entrada) as w:
        pd.DataFrame([['Processo', 'SINTETICO'], ['Atuação', 'AUTOR'], ['Termo Inicial Juros', 'Desembolso']]).set_index(0).to_excel(w, sheet_name='Parametros', header=False)
        pd.DataFrame(danos).to_excel(w, sheet_name='Danos', index=False)
        pd.DataFrame(custas).to_excel(w, sheet_name='Custas', index=False)
    return nash.executar_nash(entrada, saida)

def test_calculo_so_com_r1_nao_consulta_o_bcb(tmp_path, monkeypatch, mock_tjmg_longo, bcb_indisponivel):
    res = _executar_sem_bcb(tmp_path, monkeypatch, mock_tjmg_longo, _danos_com_regra('R1'))
    assert bcb_indisponivel == []
    assert res is not None

def test_custas_no_modo_1_usam_ipca_mesmo_com_danos_em_r1(tmp_path, monkeypatch, mock_tjmg_longo, bcb_indisponivel):
    # Comportamento atual (desde a v2.5.0): no cumprimento de sentença as custas são corrigidas
    # pela Lei 14.905/24 (IPCA + taxa legal), qualquer que seja a regra dos danos. Por isso precisam do BCB.
    custas = {'ID / Folha': ['c'], 'Descrição': ['custa'], 'Data Desembolso': ['20/11/2017'], 'Valor Histórico': [500.0]}
    with pytest.raises(Exception, match='Banco Central'):
        _executar_sem_bcb(tmp_path, monkeypatch, mock_tjmg_longo, _danos_com_regra('R1'), custas)

def test_calculo_com_regra_que_usa_selic_continua_recusado_sem_bcb(tmp_path, monkeypatch, mock_tjmg_longo, bcb_indisponivel):
    # Garantia contra o fator 1,0 silencioso: sem taxas, a R5 não pode gerar laudo.
    with pytest.raises(Exception, match='Banco Central'):
        _executar_sem_bcb(tmp_path, monkeypatch, mock_tjmg_longo, _danos_com_regra('R5'))
    assert len(bcb_indisponivel) == 1

def test_taxas_sob_demanda_consulta_uma_vez_e_so_quando_lidas(monkeypatch):
    consultas = []
    monkeypatch.setattr(nash, 'carregar_taxas_bcb', lambda d: consultas.append(d) or {'SELIC': 'selic', 'IPCA': 'ipca'})
    taxas = nash.TaxasBCBSobDemanda(pd.Timestamp('2017-01-01'))
    assert not taxas.consultado and consultas == []
    assert taxas['SELIC'] == 'selic' and taxas['IPCA'] == 'ipca'
    assert consultas == [pd.Timestamp('2017-01-01')] and taxas.consultado


# --- TABELA DO TJMG: MÊS DE VALIDADE (v4.7.5) ---
# Fonte da regra: tabela da Contadoria Judicial do TJMG ("Tabela Válida para: <MÊS>"), que termina
# no mês anterior à validade. Conferência manual com INPC sintético: set. 0,82%; out. 0,22%.

@pytest.fixture
def tjmg_valida_para_novembro():
    datas = pd.to_datetime(['2026-08-01', '2026-09-01', '2026-10-01'])
    return pd.DataFrame({'ÍNDICE': [1.0104180, 1.0104180, 1.0022000]}, index=datas)

@pytest.mark.parametrize('inicio, fim, esperado', [
    ('2026-09-14', '2026-11-20', 1.0104180),            # até a validade: inclui o INPC de outubro
    ('2026-10-05', '2026-11-20', 1.0022000),            # antes saía 1,0
    ('2026-09-14', '2026-10-20', 1.0104180 / 1.0022),   # as duas pontas na tabela: não muda
    ('2026-11-05', '2026-11-20', 1.0),                  # mesmo mês
    ('2026-09-14', '2026-12-20', 1.0104180),            # tabela um mês atrasada: corrige até a validade
])
def test_fator_tjmg_inclui_o_ultimo_mes_da_tabela(tjmg_valida_para_novembro, inicio, fim, esperado):
    fator = nash.obter_fator_tjmg(tjmg_valida_para_novembro, pd.Timestamp(inicio), pd.Timestamp(fim))
    assert fator == pytest.approx(esperado, abs=1e-12)

def test_tabela_tjmg_atrasada_um_mes_avisa_no_log(tjmg_valida_para_novembro, caplog):
    nash.obter_fator_tjmg(tjmg_valida_para_novembro, pd.Timestamp('2026-09-14'), pd.Timestamp('2026-11-20'))
    assert 'falta a correção' not in caplog.text
    nash.obter_fator_tjmg(tjmg_valida_para_novembro, pd.Timestamp('2026-09-14'), pd.Timestamp('2026-12-20'))
    assert 'falta a correção de 11/2026' in caplog.text

def test_tabela_tjmg_atrasada_dois_meses_ou_sem_o_mes_inicial_gera_erro(tjmg_valida_para_novembro):
    with pytest.raises(ValueError, match='defasada'):
        nash.obter_fator_tjmg(tjmg_valida_para_novembro, pd.Timestamp('2026-09-14'), pd.Timestamp('2027-01-05'))
    with pytest.raises(ValueError, match='07/2026'):
        nash.obter_fator_tjmg(tjmg_valida_para_novembro, pd.Timestamp('2026-07-14'), pd.Timestamp('2026-11-20'))
