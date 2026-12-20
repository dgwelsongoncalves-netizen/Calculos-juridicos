"""Testes do modo 4: sucumbência do cliente (sucumbencia.py), sempre com dados sintéticos.

Índices simulados (os mesmos da seção 4 de test_nash.py):
  TJMG 1% a.m. | IPCA 0,4% a.m. | Selic 1% a.m. => taxa legal (Selic - IPCA) = 0,6% a.m.
Os valores esperados são calculados à mão a partir desses índices. Como o motor calcula até
hoje, o número de meses é contado até o mês atual.
"""
import openpyxl
import pandas as pd
import pytest

import nash
import sucumbencia

nash.preload_heavy_libs()

IPCA, SELIC, TJMG = 0.004, 0.01, 0.01
TAXA_LEGAL = SELIC - IPCA


@pytest.fixture
def mock_tjmg_longo():
    dates = pd.date_range(start='2015-01-01', end='2030-12-01', freq='MS')
    indices = [(1 + TJMG) ** i for i in range(len(dates))][::-1]
    return pd.DataFrame({'ÍNDICE': indices}, index=dates)


@pytest.fixture
def mock_bcb_distinto():
    dates = pd.date_range(start='2015-01-01', end='2030-12-01', freq='MS')
    serie = lambda nome, taxa: pd.DataFrame({nome: [taxa] * len(dates)}, index=dates)
    return {'SELIC': serie('SELIC', SELIC), 'IPCA': serie('IPCA', IPCA), 'TAXA_LEGAL': serie('TAXA_LEGAL', TAXA_LEGAL),
            'IPCA_E': serie('IPCA_E', IPCA), 'POUPANCA': serie('POUPANCA', 0.005)}


@pytest.fixture
def rodar(tmp_path, monkeypatch, mock_tjmg_longo, mock_bcb_distinto):
    """Executa o motor com planilha sintética. Devolve (resultado, linhas do laudo como texto)."""
    monkeypatch.setattr(nash, 'carregar_tjmg', lambda: mock_tjmg_longo)
    monkeypatch.setattr(nash, 'carregar_taxas_bcb', lambda _d: mock_bcb_distinto)
    monkeypatch.setattr(nash, 'converter_para_pdf', lambda _p: False)

    def _rodar(params, danos=None, custas=None):
        entrada, saida = tmp_path / 'entrada.xlsx', tmp_path / 'laudo entrada.xlsx'
        danos = danos or {'ID / Folha': [], 'Descrição': [], 'Data Desembolso': [], 'Valor Histórico': [], 'Regra': []}
        custas = custas or {'ID / Folha': [], 'Descrição': [], 'Data Desembolso': [], 'Valor Histórico': []}
        with pd.ExcelWriter(entrada) as w:
            pd.DataFrame(params).set_index(0).to_excel(w, sheet_name='Parametros', header=False)
            pd.DataFrame(danos).to_excel(w, sheet_name='Danos', index=False)
            pd.DataFrame(custas).to_excel(w, sheet_name='Custas', index=False)
        res = nash.executar_nash(entrada, saida)
        texto = []
        if saida.exists():
            ws = openpyxl.load_workbook(saida).active
            texto = [' | '.join(str(c) for c in r if c is not None) for r in ws.iter_rows(values_only=True)]
        return res, texto
    return _rodar


def meses_ate_hoje(ano, mes):
    """Meses de mes/ano até o mês atual, inclusive (contagem do IPCA e da taxa legal)."""
    hoje = pd.Timestamp.today()
    return (hoje.year - ano) * 12 + hoje.month - mes + 1


def params(*extras):
    base = {'Processo': 'SINTETICO', 'Modo de Cálculo': sucumbencia.MODO_SUCUMBENCIA, 'Atuação': 'AUTOR',
            'Desfecho': 'Improcedência', 'Regra Sucumbência': 'R6', 'Valor Causa Original': '10000',
            'Data Propositura': '15/01/2020', 'Honorários Sucumbência (%)': '10',
            'Juros Honorários a partir de': 'Trânsito em julgado'}
    for chave, valor in extras:
        base[chave] = valor
    return [[k, v] for k, v in base.items() if v is not None]


# Honorários de 10% sobre 10.000 corrigidos pelo IPCA de 01/2020 até hoje (art. 85, §2º, CPC; Súm. 14 STJ).
def hon_sem_juros(perc=0.10):
    return 10000 * (1 + IPCA) ** meses_ate_hoje(2020, 1) * perc


# --- 1. Honorários de sucumbência ---
def test_improcedencia_sem_transito_so_correcao(rodar):
    # Sem trânsito (ex.: decidir se vale recorrer): juros não iniciados, só correção monetária.
    res, laudo = rodar(params())
    assert res['honorarios_parte_adversa'] == pytest.approx(hon_sem_juros(), abs=0.01)
    assert res['perda_sucumbencia'] == pytest.approx(hon_sem_juros(), abs=0.01)
    assert res['resultado'] == sucumbencia.DESFECHO_IMPROCEDENCIA
    assert any('Não iniciados' in linha for linha in laudo)


def test_nao_contamina_indicadores_de_recebiveis(rodar):
    # Créditos, custas a recuperar e honorários a receber são zero: nada disso é recebível.
    res, _ = rodar(params())
    for chave in ('total_creditos_atualizado', 'total_custas_atualizado', 'total_honorarios_atualizado', 'valor_evitado_analytics'):
        assert res[chave] == 0.0


def test_majoracao_recursal_soma_ao_percentual(rodar):
    # Art. 85, §11, CPC: 10% + 5% = 15%.
    res, _ = rodar(params(('Majoração Recursal (%)', '5')))
    assert res['honorarios_parte_adversa'] == pytest.approx(hon_sem_juros(0.15), abs=0.01)


def test_majoracao_acima_do_teto_gera_erro(rodar):
    # 10% + 12% = 22% > 20% (art. 85, §11, CPC).
    with pytest.raises(nash.EntradaInvalidaError, match='teto'):
        rodar(params(('Majoração Recursal (%)', '12')))


def test_juros_desde_o_transito(rodar):
    # R6: IPCA de 01/2020 até hoje e taxa legal (0,6% a.m.) de 03/2025 até hoje.
    res, _ = rodar(params(('Data do Trânsito', '10/03/2025')))
    esperado = hon_sem_juros() * (1 + TAXA_LEGAL * meses_ate_hoje(2025, 3))
    assert res['honorarios_parte_adversa'] == pytest.approx(esperado, abs=0.01)


def test_juros_desde_a_intimacao(rodar):
    res, _ = rodar(params(('Data do Trânsito', '10/03/2025'), ('Juros Honorários a partir de', 'Intimação para pagamento'),
                          ('Data Intimação Pagamento', '10/06/2025')))
    esperado = hon_sem_juros() * (1 + TAXA_LEGAL * meses_ate_hoje(2025, 6))
    assert res['honorarios_parte_adversa'] == pytest.approx(esperado, abs=0.01)


def test_intimacao_ainda_nao_ocorrida_calcula_sem_juros(rodar):
    # Trânsito já ocorreu, mas o termo escolhido é a intimação, que ainda não houve.
    res, laudo = rodar(params(('Data do Trânsito', '10/03/2025'), ('Juros Honorários a partir de', 'Intimação para pagamento')))
    assert res['honorarios_parte_adversa'] == pytest.approx(hon_sem_juros(), abs=0.01)
    assert any('intimação para pagamento ainda não ocorreu' in linha for linha in laudo)


def test_honorarios_fixos_r1_desde_a_sentenca_com_juros_do_transito(rodar):
    # Art. 85, §8º, CPC: R$ 3.000 fixados em 10/05/2024. R1: TJMG 1% a.m. desde a sentença e juros
    # de 1% a.m. desde o trânsito (08/2024).
    hoje = pd.Timestamp.today()
    variacoes_tjmg = (hoje.year - 2024) * 12 + hoje.month - 5
    meses_juros = (hoje.year - 2024) * 12 + hoje.month - 8
    res, _ = rodar(params(('Regra Sucumbência', 'R1'), ('Honorários Fixos (R$)', '3000'), ('Data da Sentença', '10/05/2024'),
                          ('Data do Trânsito', '10/08/2024')))
    esperado = 3000 * (1 + TJMG) ** variacoes_tjmg * (1 + 0.01 * meses_juros)
    assert res['honorarios_parte_adversa'] == pytest.approx(esperado, abs=0.01)


def test_regra_vem_da_aba_2_quando_parametro_em_branco(rodar):
    # Sem 'Regra Sucumbência', vale a regra predominante dos pedidos (R1 = TJMG puro, sem juros).
    danos = {'ID / Folha': ['P1'], 'Descrição': ['Pedido'], 'Data Desembolso': ['10/01/2020'], 'Valor Histórico': [1000.0], 'Regra': ['R1']}
    res, _ = rodar(params(('Regra Sucumbência', None)), danos=danos)
    assert res['honorarios_parte_adversa'] == pytest.approx(10000 * (1 + TJMG) ** (meses_ate_hoje(2020, 1) - 1) * 0.10, abs=0.01)


# --- 2. Custas ---
CUSTAS_MISTAS = {'ID / Folha': ['C1', 'C2'], 'Descrição': ['Custas iniciais', '[ADVERSA] Preparo do réu'],
                 'Data Desembolso': ['10/02/2025', '10/02/2025'], 'Valor Histórico': [500.0, 1000.0]}


def test_custas_da_cliente_e_da_parte_adversa(rodar):
    # Cliente: 500 só com correção (IPCA desde 02/2025).
    # Adversa (art. 82, §2º): 1.000 com IPCA desde 02/2025 e taxa legal desde o trânsito (03/2025), x 50%.
    res, _ = rodar(params(('Data do Trânsito', '10/03/2025'), ('Proporção Custas (%)', '50%')), custas=CUSTAS_MISTAS)
    ipca_custas = (1 + IPCA) ** meses_ate_hoje(2025, 2)
    juros = TAXA_LEGAL * meses_ate_hoje(2025, 3)
    cliente = 500 * ipca_custas
    adversa = 1000 * ipca_custas * (1 + juros) * 0.5
    honorarios = hon_sem_juros() * (1 + juros)
    assert res['custas_cliente'] == pytest.approx(cliente, abs=0.01)
    assert res['custas_parte_adversa'] == pytest.approx(adversa, abs=0.01)
    assert res['perda_sucumbencia'] == pytest.approx(cliente + adversa + honorarios, abs=0.03)


def test_linha_sunk_entra_como_custa_da_cliente(rodar):
    custas = {'ID / Folha': ['C1'], 'Descrição': ['[SUNK] Perícia'], 'Data Desembolso': ['10/02/2025'], 'Valor Histórico': [500.0]}
    res, _ = rodar(params(), custas=custas)
    assert res['custas_cliente'] == pytest.approx(500 * (1 + IPCA) ** meses_ate_hoje(2025, 2), abs=0.01)


# --- 3. Justiça gratuita da cliente (art. 98, §3º, CPC) ---
def test_jg_da_cliente_suspende_o_devido_a_parte_adversa(rodar):
    res, laudo = rodar(params(('Data do Trânsito', '10/03/2025'), ('JG do Cliente', 'Sim')), custas=CUSTAS_MISTAS)
    devido = res['honorarios_parte_adversa'] + res['custas_parte_adversa']
    assert res['perda_suspensa'] == pytest.approx(devido, abs=0.01)
    assert res['perda_sucumbencia'] == pytest.approx(res['custas_cliente'], abs=0.01)  # só o que a cliente já gastou
    assert any('SUSPENSA até 10/03/2030' in linha for linha in laudo)  # 5 anos do trânsito


# --- 4. Pretensão não acolhida (informativo) ---
def test_pretensao_fica_fora_do_total(rodar):
    # R6 com juros desde o desembolso (termo padrão): 50.000 x IPCA x (1 + taxa legal), de 01/2020 até hoje.
    danos = {'ID / Folha': ['P1'], 'Descrição': ['Dano material'], 'Data Desembolso': ['10/01/2020'],
             'Valor Histórico': [50000.0], 'Regra': ['R6']}
    res, _ = rodar(params(), danos=danos)
    m = meses_ate_hoje(2020, 1)
    assert res['pretensao_nao_acolhida'] == pytest.approx(50000 * (1 + IPCA) ** m * (1 + TAXA_LEGAL * m), abs=0.05)
    assert res['perda_sucumbencia'] == pytest.approx(hon_sem_juros(), abs=0.01)


def test_valor_pedido_inicial_tem_prioridade(rodar):
    danos = {'ID / Folha': ['P1'], 'Descrição': ['Dano'], 'Data Desembolso': ['10/01/2020'], 'Valor Histórico': [1.0],
             'Regra': ['R6'], 'Valor Pedido Inicial': [2000.0], 'Data do Pedido': ['10/01/2021']}
    res, _ = rodar(params(('Termo Inicial Juros', 'Propositura')), danos=danos)
    # Correção desde 01/2021 (Data do Pedido) e juros desde a propositura (01/2020).
    esperado = 2000 * (1 + IPCA) ** meses_ate_hoje(2021, 1) * (1 + TAXA_LEGAL * meses_ate_hoje(2020, 1))
    assert res['pretensao_nao_acolhida'] == pytest.approx(esperado, abs=0.05)


# --- 5. Extinção sem resolução de mérito ---
def test_extincao_parcial_usa_proporcao_e_nao_conta_custas_da_cliente(rodar):
    custas = {'ID / Folha': ['C1'], 'Descrição': ['Custas iniciais'], 'Data Desembolso': ['10/02/2025'], 'Valor Histórico': [500.0]}
    res, laudo = rodar(params(('Desfecho', 'Extinção sem mérito (parcial)'), ('Proporção Honorários (%)', '40%')), custas=custas)
    assert res['resultado'] == sucumbencia.DESFECHO_EXTINCAO_PARCIAL
    assert res['honorarios_parte_adversa'] == pytest.approx(hon_sem_juros() * 0.4, abs=0.01)
    assert res['perda_sucumbencia'] == pytest.approx(hon_sem_juros() * 0.4, abs=0.01)
    assert res['custas_cliente'] > 500  # continuam no laudo, mas fora da perda
    assert any('processo prossegue' in linha for linha in laudo)


def test_extincao_total(rodar):
    res, laudo = rodar(params(('Desfecho', 'Extinção sem mérito (total)')))
    assert res['resultado'] == sucumbencia.DESFECHO_EXTINCAO_TOTAL
    assert any('art. 485' in linha for linha in laudo)


# --- 6. Validações ---
@pytest.mark.parametrize('extras, trecho', [
    ((('Atuação', 'RÉU'),), 'polo ativo'),
    ((('Honorários Fixos (R$)', '3000'), ('Data da Sentença', '10/05/2024'), ('Majoração Recursal (%)', '5')), 'já majorado'),
    ((('Honorários Fixos (R$)', '3000'),), 'Data da Sentença'),
    ((('Valor Causa Original', None),), 'Valor Causa Original'),
    ((('Desfecho', 'Procedência'),), 'não reconhecido'),
])
def test_entradas_invalidas(rodar, extras, trecho):
    with pytest.raises(nash.EntradaInvalidaError, match=trecho):
        rodar(params(*extras))


# --- 7. Os demais modos não são afetados ---
def test_modo_sentenca_com_campo_de_modo_continua_igual(rodar):
    # A interface passa a gravar 'Modo de Cálculo' em todos os modos. No modo 1, o campo é ignorado.
    p = [['Processo', 'SINTETICO'], ['Modo de Cálculo', 'SENTENCA'], ['Base Honorários', 'VALOR DA CAUSA'],
         ['Valor Causa Original', '1000'], ['Data Propositura', '15/01/2020'], ['Honorários Sucumbência (%)', '10']]
    danos = {'ID / Folha': ['1'], 'Descrição': ['Dano'], 'Data Desembolso': ['10/01/2021'], 'Valor Histórico': [10000.0], 'Regra': ['R5']}
    res, _ = rodar(p, danos=danos)
    assert 'resultado' not in res
    assert res['total_honorarios_atualizado'] == pytest.approx(round(1000 * (1 + IPCA) ** meses_ate_hoje(2020, 1) * 0.10, 2), abs=0.01)


def test_resumo_serializavel_em_json(rodar):
    # O resumo vai para o registro gerencial (JSON). Tipos do numpy quebrariam a gravação.
    import json
    res, _ = rodar(params(('Data do Trânsito', '10/03/2025')), custas=CUSTAS_MISTAS)
    assert json.loads(json.dumps(res)) == res


# --- 8. Art. 523, §1º, CPC contra a cliente (v4.7.1) ---
# Sem pagamento voluntário em 15 dias, multa de 10% e honorários de 10% sobre o devido.
def test_art523_sem_pagamento_acrescenta_20_por_cento(rodar):
    res, laudo = rodar(params(('Data do Trânsito', '10/03/2025'), ('Pagamento Voluntário 15d', 'Não')))
    devido = hon_sem_juros() * (1 + TAXA_LEGAL * meses_ate_hoje(2025, 3))
    assert res['acrescimos_art_523'] == pytest.approx(devido * 0.20, abs=0.02)
    assert res['perda_sucumbencia'] == pytest.approx(devido * 1.20, abs=0.02)
    assert any('art. 523, §1º' in linha for linha in laudo)


def test_art523_nao_se_aplica_nao_acrescenta(rodar):
    res, _ = rodar(params(('Data do Trânsito', '10/03/2025'), ('Pagamento Voluntário 15d', 'Não se aplica')))
    assert res['acrescimos_art_523'] == 0.0


def test_art523_parcial_abate_na_data_e_incide_sobre_o_saldo(rodar):
    # R6, honorários de 10% sobre 10.000 (propositura 01/2020), juros desde o trânsito (03/2025).
    # Pagamento de 500 em 10/06/2025:
    #   capital na data = 1.000 x 1,004^66 (IPCA de 01/2020 a 06/2025); juros = capital x 0,6% x 4 meses (03 a 06/2025).
    #   imputação (art. 354 CC): juros primeiro, o restante no capital.
    #   de 07/2025 até hoje (k meses): capital x 1,004^k e juros simples de 0,6% a.m. sobre o capital corrigido.
    #   multa e honorários de 10% sobre o saldo de hoje; o valor pago entra na perda corrigido pelo IPCA.
    capital = 1000 * (1 + IPCA) ** 66
    juros = capital * TAXA_LEGAL * 4
    capital_restante = capital - (500 - juros)
    k = meses_ate_hoje(2025, 6) - 1
    capital_hoje = capital_restante * (1 + IPCA) ** k
    saldo = capital_hoje * (1 + TAXA_LEGAL * k)
    pago_corrigido = 500 * (1 + IPCA) ** k
    res, laudo = rodar(params(('Data do Trânsito', '10/03/2025'), ('Pagamento Voluntário 15d', 'Parcial'),
                              ('Valor Pagamento Parcial (R$)', '500'), (nash.CAMPO_DATA_PAGAMENTO_PARCIAL, '10/06/2025')))
    assert res['acrescimos_art_523'] == pytest.approx(saldo * 0.20, abs=0.02)
    assert res['pagamento_parcial_corrigido'] == pytest.approx(pago_corrigido, abs=0.01)
    assert res['perda_sucumbencia'] == pytest.approx(saldo * 1.20 + pago_corrigido, abs=0.05)
    assert any('imputado nos juros' in linha for linha in laudo)


def test_art523_parcial_sem_data_gera_erro(rodar):
    with pytest.raises(nash.EntradaInvalidaError, match='Parcial'):
        rodar(params(('Data do Trânsito', '10/03/2025'), ('Pagamento Voluntário 15d', 'Parcial'), ('Valor Pagamento Parcial (R$)', '500')))


def test_art523_com_termo_intimacao_exige_data_da_intimacao(rodar):
    with pytest.raises(nash.EntradaInvalidaError, match='Intimação'):
        rodar(params(('Data do Trânsito', '10/03/2025'), ('Pagamento Voluntário 15d', 'Não'),
                     ('Juros Honorários a partir de', 'Intimação para pagamento')))


def test_art523_com_jg_da_cliente_fica_suspenso(rodar):
    res, _ = rodar(params(('Data do Trânsito', '10/03/2025'), ('Pagamento Voluntário 15d', 'Não'), ('JG do Cliente', 'Sim')))
    assert res['perda_sucumbencia'] == 0.0
    assert res['perda_suspensa'] == pytest.approx((res['honorarios_parte_adversa']) * 1.20, abs=0.02)


def test_juros_sobre_custas_nao_deixa_custas_adversa_so_com_correcao(rodar):
    res, _ = rodar(params(('Data do Trânsito', '10/03/2025'), ('Juros sobre Custas', 'Não (Sem Juros)')), custas=CUSTAS_MISTAS)
    assert res['custas_parte_adversa'] == pytest.approx(1000 * (1 + IPCA) ** meses_ate_hoje(2025, 2), abs=0.01)


def test_secoes_do_laudo_numeradas_sem_lacuna(rodar):
    # Sem art. 523 não há a seção de cumprimento; a numeração não pode pular (antes ia de 3 para 5).
    import re
    _, laudo = rodar(params())
    numeros = [int(m.group(1)) for linha in laudo if (m := re.match(r'^(\d)\. [A-ZÁÉÍÓÚÇÃÕ]', linha))]
    assert numeros == list(range(1, len(numeros) + 1)) and len(numeros) == 5


def test_modo4_com_r1_nao_consulta_o_bcb(rodar, monkeypatch):
    # R1 (TJMG + 1% a.m.) não usa taxa do BCB: o cálculo sai mesmo com a API e o cache fora do ar.
    consultas = []
    def falhar(d):
        consultas.append(d)
        raise Exception("Sem conexão API do Banco Central e não há cache local disponível.")
    monkeypatch.setattr(nash, 'carregar_taxas_bcb', falhar)
    res, _ = rodar(params(('Regra Sucumbência', 'R1')))
    assert consultas == [] and res is not None
