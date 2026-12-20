"""Modo 4 do Nash: sucumbência do cliente (polo ativo).

Calcula o custo de uma derrota da cliente autora, quando o pedido é julgado improcedente
(art. 487, I, CPC) ou o processo é extinto sem resolução de mérito (art. 485, CPC), no todo ou
só em relação a um dos réus.

O resultado tem três blocos, que não se misturam:
  (a) desembolso efetivo: custas pagas pela cliente, atualizadas;
  (b) valores devidos à parte adversa: honorários de sucumbência (art. 85, CPC) e custas que ela
      adiantou e a cliente deve reembolsar (art. 82, §2º, CPC). Com justiça gratuita da
      cliente, a exigibilidade fica suspensa (art. 98, §3º, CPC);
  (c) pretensão não acolhida: o valor pedido, atualizado. É só informativo e fica fora do total,
      porque não é dinheiro que saiu do bolso da cliente.

Arquitetura (docs/decisoes/0001): este módulo não importa o nash.py. Recebe o módulo do motor
como parâmetro (`motor`) e reaproveita os índices e as regras R1 a R7 sem alterá-los. O núcleo
(`calcular`) não lê arquivos nem escreve laudos: recebe dados e devolve um `ResultadoSucumbencia`.
"""
from __future__ import annotations

import hashlib
import logging
import unicodedata
import uuid
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Callable

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

# Nomes de campos e opções compartilhados com a interface (arquivo leve, sem pandas).
from opcoes_sucumbencia import (
    CAMPO_DATA_INTIMACAO, CAMPO_DESFECHO, CAMPO_JG_CLIENTE, CAMPO_JUROS_HONORARIOS, CAMPO_MAJORACAO,
    CAMPO_MODO, CAMPO_REGRA, DESFECHO_EXTINCAO_PARCIAL, DESFECHO_EXTINCAO_TOTAL, DESFECHO_IMPROCEDENCIA,
    MARCADOR_CUSTA_ADVERSA, MODO_SUCUMBENCIA, OPCOES_DESFECHO, OPCOES_JUROS_HONORARIOS, TERMO_INTIMACAO,
    TERMO_TRANSITO,
)

log = logging.getLogger("nash.sucumbencia")

FUNDAMENTO_DESFECHO = {
    DESFECHO_IMPROCEDENCIA: "Improcedência (art. 487, I, CPC). Honorários: art. 85, §2º, CPC.",
    DESFECHO_EXTINCAO_TOTAL: "Extinção sem resolução de mérito (art. 485, CPC). Honorários: art. 85, §§ 2º e 6º, CPC.",
    DESFECHO_EXTINCAO_PARCIAL: "Extinção sem resolução de mérito em relação a um dos réus (art. 485, CPC); "
                               "o processo prossegue quanto aos demais. Honorários: art. 85, §§ 2º e 6º, CPC.",
}

# Art. 85, §11, CPC: a majoração recursal não pode ultrapassar os limites dos §§ 2º e 3º (20%).
TETO_HONORARIOS = 0.20
TOLERANCIA_PERCENTUAL = 1e-9
# Art. 98, §3º, CPC: condição suspensiva por 5 anos após o trânsito em julgado.
ANOS_SUSPENSAO_JG = 5
# Art. 523, §1º, CPC: sem pagamento voluntário em 15 dias, multa de 10% e honorários de 10%.
PERCENTUAL_MULTA_523 = 0.10
PERCENTUAL_HONORARIOS_523 = 0.10
STATUS_523_NAO = "NAO"
STATUS_523_PARCIAL = "PARCIAL"

REGRAS_VALIDAS = ("R1", "R2", "R3", "R4", "R5", "R6", "R7")
REGRA_PADRAO = "R6"  # Lei 14.905/24, usada só se nem o parâmetro nem a Aba 2 indicarem a regra

NOME_ABA_LAUDO = "Sucumbência do Cliente"
CASAS_FATOR = "0.0000000"
FORMATO_MOEDA = "R$ #,##0.00"
FORMATO_PERCENTUAL = "0.00%"
FORMATO_DATA = "%d/%m/%Y"


class EntradaSucumbenciaError(ValueError):
    """Dado de entrada inválido no modo sucumbência. O nash.py converte em EntradaInvalidaError."""


# ---------------------------------------------------------------------------
# Estruturas de dados
# ---------------------------------------------------------------------------
@dataclass
class ParametrosSucumbencia:
    """Parâmetros do cálculo, já validados. Datas ausentes são pd.NaT."""
    processo: str
    desfecho: str
    regra: str
    is_fazenda: bool
    perc_honorarios: float
    majoracao_recursal: float
    honorarios_fixos: float
    valor_causa: float
    data_propositura: Any
    data_sentenca: Any
    proporcao_honorarios: float
    proporcao_custas: float
    termo_juros_honorarios: str
    data_transito: Any
    data_intimacao: Any
    jg_cliente: bool
    termo_juros_pedidos: str
    datas_termo_pedidos: dict
    data_calculo: Any
    juros_sobre_custas: bool = True
    status_523: str = ""             # "", STATUS_523_NAO ou STATUS_523_PARCIAL
    valor_pago_parcial: float = 0.0
    data_pago_parcial: Any = None

    @property
    def data_juros_honorarios(self):
        return self.data_transito if self.termo_juros_honorarios == TERMO_TRANSITO else self.data_intimacao

    def juros_ativos_em(self, data) -> bool:
        """True se o termo dos juros (trânsito ou intimação) já ocorreu na data informada."""
        d = self.data_juros_honorarios
        return pd.notna(d) and d <= data

    @property
    def juros_iniciados(self) -> bool:
        return self.juros_ativos_em(self.data_calculo)


@dataclass
class Fatores:
    """Acesso às funções de índice do motor (nash.py), sem alterá-las.

    `atualizar` usa a mesma função que o modo 1 aplica a cada item da Aba 2. `correcao_pura`
    devolve só a correção monetária (sem juros). `custas` segue o critério das custas do modo 1
    (IPCA + taxa legal, ou EC 113 contra a Fazenda).
    """
    motor: Any
    tabela_tjmg: Any
    df_bcb: Any
    is_fazenda: bool

    def atualizar(self, regra: str, d_cm, d_jur, d_calc) -> tuple[float, float]:
        m, tj, bcb = self.motor, self.tabela_tjmg, self.df_bcb
        if self.is_fazenda:
            return m.calc_fazenda_publica(bcb, d_cm, d_jur, d_calc)
        funcoes: dict[str, Callable] = {
            "R1": lambda: m.calc_tjmg_juros(tj, d_cm, d_jur, d_calc),
            "R2": lambda: m.calc_selic_pura(bcb, d_cm, d_jur, d_calc),
            "R3": lambda: m.calc_tjmg_juros_selic(tj, bcb, d_cm, d_jur, d_calc),
            "R4": lambda: m.calc_tjmg_leinova(tj, bcb, d_cm, d_jur, d_calc),
            "R5": lambda: m.calc_selic_leinova(bcb, d_cm, d_jur, d_calc),
            "R6": lambda: m.calc_leinova_pura(bcb, d_cm, d_jur, d_calc),
            "R7": lambda: m.calc_tjmg_taxalegal_retroativa(tj, bcb, d_cm, d_jur, d_calc),
        }
        return funcoes[regra]()

    def correcao_pura(self, regra: str, d_ini, d_fim) -> float:
        return self.motor.fator_correcao_monetaria_pura(regra, self.tabela_tjmg, self.df_bcb, d_ini, d_fim, self.is_fazenda)

    def custas(self, d_cm, d_jur, d_calc) -> tuple[float, float]:
        if self.is_fazenda:
            return self.motor.calc_fazenda_publica(self.df_bcb, d_cm, d_jur, d_calc)
        return self.motor.calc_leinova_pura(self.df_bcb, d_cm, d_jur, d_calc)


@dataclass
class ItemCusta:
    id_folha: str
    descricao: str
    data: Any
    valor_historico: float
    fator_cm: float
    fator_juros: float
    proporcao: float
    valor_atualizado: float


@dataclass
class ItemPedido:
    id_folha: str
    descricao: str
    data: Any
    valor: float
    regra: str
    data_juros: Any
    fator_cm: float
    fator_juros: float
    valor_atualizado: float


@dataclass
class Honorarios:
    fixos: bool
    base: float
    data_inicio_correcao: Any
    perc_fixado: float
    majoracao: float
    perc_total: float
    proporcao: float
    fator_cm: float
    fator_juros: float
    principal: float
    juros: float

    @property
    def total(self) -> float:
        return self.principal + self.juros


@dataclass
class Cumprimento523:
    """Acréscimos do art. 523, §1º, CPC quando a cliente não paga (ou paga em parte) em 15 dias.

    No pagamento parcial, segue o critério do modo 1 (v4.6.7): a dívida é apurada na data do
    pagamento, o valor pago é imputado primeiro nos juros e depois no capital (art. 354 CC), e o
    saldo restante é atualizado até hoje. Multa e honorários de 10% incidem sobre esse saldo.
    """
    status: str
    base: float                    # saldo sobre o qual incidem os 10% + 10% (hoje)
    multa: float
    honorarios: float
    data_pagamento: Any = None
    valor_pago: float = 0.0
    valor_pago_corrigido: float = 0.0
    devido_principal_na_data: float = 0.0
    devido_juros_na_data: float = 0.0
    juros_abatidos: float = 0.0
    principal_abatido: float = 0.0
    excesso: float = 0.0

    @property
    def acrescimos(self) -> float:
        return self.multa + self.honorarios

    @property
    def valor_pago_efetivo_corrigido(self) -> float:
        """Parte do pagamento que quitou dívida (o excesso deve ser restituído), corrigida até hoje."""
        if self.valor_pago <= 0:
            return 0.0
        return self.valor_pago_corrigido * (self.valor_pago - self.excesso) / self.valor_pago


@dataclass
class ResultadoSucumbencia:
    params: ParametrosSucumbencia
    honorarios: Honorarios
    custas_cliente: list[ItemCusta] = field(default_factory=list)
    custas_adversa: list[ItemCusta] = field(default_factory=list)
    pedidos: list[ItemPedido] = field(default_factory=list)
    cumprimento: Cumprimento523 | None = None

    @property
    def total_custas_cliente(self) -> float:
        return round(sum(c.valor_atualizado for c in self.custas_cliente), 2)

    @property
    def total_custas_adversa(self) -> float:
        return round(sum(c.valor_atualizado for c in self.custas_adversa), 2)

    @property
    def devido_sem_abatimento(self) -> float:
        """Honorários + custas a reembolsar, atualizados até hoje, sem descontar pagamento parcial."""
        return round(round(self.honorarios.total, 2) + self.total_custas_adversa, 2)

    @property
    def devido_parte_adversa(self) -> float:
        """O que a cliente ainda deve à parte vencedora hoje, já com os acréscimos do art. 523."""
        c = self.cumprimento
        if c is None:
            return self.devido_sem_abatimento
        principal = c.base if c.status == STATUS_523_PARCIAL else self.devido_sem_abatimento
        return round(principal + c.acrescimos, 2)

    @property
    def pago_parcial_na_perda(self) -> float:
        """Pagamento parcial já feito à parte adversa (desembolso efetivo), corrigido até hoje."""
        return round(self.cumprimento.valor_pago_efetivo_corrigido, 2) if self.cumprimento else 0.0

    @property
    def custas_cliente_na_perda(self) -> float:
        # Na extinção parcial o processo prossegue: as custas da cliente ainda podem ser
        # recuperadas do réu remanescente e não são contadas como perda.
        return 0.0 if self.params.desfecho == DESFECHO_EXTINCAO_PARCIAL else self.total_custas_cliente

    @property
    def perda_exigivel(self) -> float:
        devido = 0.0 if self.params.jg_cliente else self.devido_parte_adversa
        return round(self.custas_cliente_na_perda + self.pago_parcial_na_perda + devido, 2)

    @property
    def perda_suspensa(self) -> float:
        return self.devido_parte_adversa if self.params.jg_cliente else 0.0

    @property
    def pretensao_nao_acolhida(self) -> float:
        return round(sum(p.valor_atualizado for p in self.pedidos), 2)

    @property
    def fim_suspensao_jg(self):
        """Data até a qual a exigibilidade fica suspensa (art. 98, §3º, CPC), ou NaT se não houver trânsito."""
        if not self.params.jg_cliente or pd.isna(self.params.data_transito):
            return pd.NaT
        return self.params.data_transito + pd.DateOffset(years=ANOS_SUSPENSAO_JG)


# ---------------------------------------------------------------------------
# Leitura e validação
# ---------------------------------------------------------------------------
def _normalizar(texto: Any) -> str:
    """Maiúsculas e sem acentos, para comparar o texto da planilha com as opções."""
    t = unicodedata.normalize("NFKD", str(texto)).encode("ascii", "ignore").decode("ascii")
    return " ".join(t.upper().split())


def _opcao(texto: Any, opcoes: dict[str, str], campo: str) -> str:
    alvo = _normalizar(texto)
    for rotulo, codigo in opcoes.items():
        if alvo in (_normalizar(rotulo), codigo):
            return codigo
    validas = ", ".join(f"'{r}'" for r in opcoes)
    raise EntradaSucumbenciaError(f"Campo '{campo}': valor '{texto}' não reconhecido. Use {validas}.")


def _regra(texto: Any) -> str | None:
    codigo = _normalizar(texto).split(" - ")[0].strip()
    return codigo if codigo in REGRAS_VALIDAS else None


def regra_predominante_dos_pedidos(df_danos: pd.DataFrame) -> str | None:
    """Regra com maior valor somado na Aba 2 (mesmo critério do modo 1), ou None."""
    pesos: dict[str, float] = {}
    for _, r in df_danos.iterrows():
        regra = _regra(r.get("Regra", ""))
        if regra:
            pesos[regra] = pesos.get(regra, 0.0) + abs(float(r["_valor"]))
    if not pesos:
        return None
    return sorted(pesos.items(), key=lambda kv: (-kv[1], kv[0]))[0][0]


def ler_pedidos(xls, motor) -> pd.DataFrame:
    """Lê a Aba 2 ('Danos') como pedidos não acolhidos. A aba é opcional.

    Usa 'Valor Pedido Inicial' e 'Data do Pedido' quando preenchidos. Caso contrário, usa
    'Valor Histórico' e 'Data Desembolso'. Devolve as colunas auxiliares _valor e _data.
    """
    if "Danos" not in xls.sheet_names:
        return pd.DataFrame(columns=["ID / Folha", "Descrição", "Regra", "Data Juros", "_valor", "_data"])
    df = pd.read_excel(xls, sheet_name="Danos").dropna(subset=["Descrição"], how="any")
    for col in ("Valor Histórico", "Valor Pedido Inicial"):
        if col not in df.columns:
            df[col] = 0.0
        df[col] = pd.Series([motor.limpar_moeda_estrito(x, f"Aba 'Danos', linha {int(i) + 2}, '{col}'") for i, x in df[col].items()],
                            index=df.index, dtype=float)
    for col in ("Data Desembolso", "Data do Pedido", "Data Juros"):
        if col not in df.columns:
            df[col] = pd.NaT
        df[col] = motor.converter_datas_estrito(df[col], "Danos", col)
    usa_pedido = df["Valor Pedido Inicial"] > 0
    df["_valor"] = df["Valor Pedido Inicial"].where(usa_pedido, df["Valor Histórico"])
    df["_data"] = df["Data do Pedido"].where(usa_pedido & df["Data do Pedido"].notna(), df["Data Desembolso"])
    df = df[df["_valor"] > 0].copy()
    sem_data = df[df["_data"].isna()]
    if not sem_data.empty:
        raise EntradaSucumbenciaError(f"Aba 'Danos', linha {int(sem_data.index[0]) + 2}: há valor pedido mas não há data "
                                      "('Data do Pedido' ou 'Data Desembolso').")
    return df


def ler_custas(xls, motor) -> pd.DataFrame:
    """Lê a Aba 3 ('Custas'). Linhas com [ADVERSA] são custas da parte adversa a reembolsar.

    Diferente do modo 1, as linhas [SUNK] entram: aqui toda custa paga pela cliente é perdida.
    """
    colunas = ["ID / Folha", "Descrição", "Data Desembolso", "Valor Histórico"]
    if "Custas" not in xls.sheet_names:
        return pd.DataFrame(columns=colunas)
    df = pd.read_excel(xls, sheet_name="Custas").dropna(subset=["Data Desembolso", "Valor Histórico"], how="all")
    if df.empty:
        return pd.DataFrame(columns=colunas)
    df["Valor Histórico"] = pd.Series([motor.limpar_moeda_estrito(x, f"Aba 'Custas', linha {int(i) + 2}, 'Valor Histórico'")
                                       for i, x in df["Valor Histórico"].items()], index=df.index, dtype=float)
    df["Data Desembolso"] = motor.converter_datas_estrito(df["Data Desembolso"], "Custas", "Data Desembolso")
    sem_data = df[(df["Valor Histórico"] != 0) & df["Data Desembolso"].isna()]
    if not sem_data.empty:
        raise EntradaSucumbenciaError(f"Aba 'Custas', linha {int(sem_data.index[0]) + 2}: há valor mas a Data Desembolso está em branco.")
    return df[(df["Valor Histórico"] > 0) & df["Data Desembolso"].notna()].copy()


def ler_parametros(get_param: Callable, motor, df_pedidos: pd.DataFrame, data_calculo) -> ParametrosSucumbencia:
    """Lê e valida os parâmetros do modo sucumbência a partir da aba 'Parametros'."""
    atuacao = _normalizar(get_param("Atuação", "AUTOR"))
    if "AUTOR" not in atuacao:
        raise EntradaSucumbenciaError("O modo 'Sucumbência do Cliente' vale só para a cliente no polo ativo (Atuação = AUTOR).")

    # Ordem de escolha da regra: parâmetro da tela > regra predominante da Aba 2 > padrão (registrada no log).
    regra, origem_regra = _regra(get_param(CAMPO_REGRA, "")), "parâmetro"
    if not regra:
        regra, origem_regra = regra_predominante_dos_pedidos(df_pedidos), "Aba 2 (predominante)"
    if not regra:
        regra, origem_regra = REGRA_PADRAO, "padrão"

    perc = motor.parse_percent(get_param("Honorários Sucumbência (%)", get_param("Honorários Sucumbência", 10.0)))
    params = ParametrosSucumbencia(
        processo=str(get_param("Processo", "N/A")),
        desfecho=_opcao(get_param(CAMPO_DESFECHO, "Improcedência"), OPCOES_DESFECHO, CAMPO_DESFECHO),
        regra=regra,
        is_fazenda=_normalizar(get_param("Fazenda Pública", "NÃO")) == "SIM",
        perc_honorarios=perc,
        majoracao_recursal=motor.parse_percent(get_param(CAMPO_MAJORACAO, 0)),
        honorarios_fixos=motor.limpar_moeda_estrito(get_param("Honorários Fixos (R$)", 0.0), "Parâmetro 'Honorários Fixos (R$)'"),
        valor_causa=motor.limpar_moeda_estrito(get_param("Valor Causa Original", 0.0), "Parâmetro 'Valor Causa Original'"),
        data_propositura=get_param("Data Propositura", pd.NaT, is_date=True),
        data_sentenca=get_param("Data da Sentença", pd.NaT, is_date=True),
        proporcao_honorarios=motor.parse_percent(get_param("Proporção Honorários (%)", 100)),
        proporcao_custas=motor.parse_percent(get_param("Proporção Custas (%)", 100)),
        termo_juros_honorarios=_opcao(get_param(CAMPO_JUROS_HONORARIOS, "Trânsito em julgado"), OPCOES_JUROS_HONORARIOS, CAMPO_JUROS_HONORARIOS),
        data_transito=get_param("Data do Trânsito", pd.NaT, is_date=True),
        data_intimacao=get_param(CAMPO_DATA_INTIMACAO, pd.NaT, is_date=True),
        jg_cliente=_normalizar(get_param(CAMPO_JG_CLIENTE, "NÃO")).startswith("SIM"),
        termo_juros_pedidos=_normalizar(get_param("Termo Inicial Juros", "DESEMBOLSO")),
        datas_termo_pedidos={
            "PROPOSITURA": get_param("Data Propositura", pd.NaT, is_date=True),
            "CITA": get_param("Data da Citação", pd.NaT, is_date=True),
            "EVENTO": get_param("Data do Evento", pd.NaT, is_date=True),
            "TRANSITO": get_param("Data do Trânsito", pd.NaT, is_date=True),
        },
        data_calculo=data_calculo,
        # Mesmo campo do modo 1. Aqui vale para as custas [ADVERSA], pelo termo dos honorários.
        juros_sobre_custas="NAO" not in _normalizar(get_param("Juros sobre Custas", "Sim")),
        status_523=_status_523(get_param("Pagamento Voluntário 15d", "")),
        valor_pago_parcial=motor.limpar_moeda_estrito(get_param("Valor Pagamento Parcial (R$)", 0.0), "Parâmetro 'Valor Pagamento Parcial (R$)'"),
        data_pago_parcial=get_param(motor.CAMPO_DATA_PAGAMENTO_PARCIAL, pd.NaT, is_date=True),
    )
    validar_parametros(params)
    log.info("modulo=sucumbencia evento=regra_aplicada regra=%s origem=%s", regra, origem_regra)
    return params


def _status_523(texto: Any) -> str:
    t = _normalizar(texto)
    if t == "NAO":
        return STATUS_523_NAO
    return STATUS_523_PARCIAL if t == "PARCIAL" else ""


def validar_parametros(p: ParametrosSucumbencia) -> None:
    """Regras de consistência. Cada erro diz o que preencher, em vez de calcular em silêncio."""
    if p.honorarios_fixos > 0:
        if p.majoracao_recursal > 0:
            raise EntradaSucumbenciaError("Honorários fixos com majoração recursal em %: informe em 'Honorários Fixos (R$)' "
                                          "o valor já majorado e deixe 'Majoração Recursal (%)' em branco.")
        if pd.isna(p.data_sentenca):
            raise EntradaSucumbenciaError("Honorários fixos exigem a 'Data da Sentença' (início da correção monetária).")
    else:
        if p.valor_causa <= 0 or pd.isna(p.data_propositura):
            raise EntradaSucumbenciaError("Os honorários sobre o valor da causa exigem 'Valor Causa Original' e 'Data Propositura'.")
        if p.perc_honorarios + p.majoracao_recursal > TETO_HONORARIOS + TOLERANCIA_PERCENTUAL:
            raise EntradaSucumbenciaError(
                f"Honorários de {p.perc_honorarios * 100:g}% + majoração recursal de {p.majoracao_recursal * 100:g}% "
                f"ultrapassam o teto de {TETO_HONORARIOS * 100:g}% (art. 85, §11, CPC).")
    if p.status_523 == STATUS_523_PARCIAL:
        if p.valor_pago_parcial <= 0 or pd.isna(p.data_pago_parcial):
            raise EntradaSucumbenciaError("O pagamento voluntário foi marcado como 'Parcial', mas o 'Valor Pagamento Parcial (R$)' "
                                          "ou a 'Data do Pagamento Parcial' não foi preenchido.")
        if p.data_pago_parcial > p.data_calculo:
            raise EntradaSucumbenciaError("A 'Data do Pagamento Parcial' é posterior à data do cálculo.")
    if p.status_523 and p.termo_juros_honorarios == TERMO_INTIMACAO and pd.isna(p.data_intimacao):
        raise EntradaSucumbenciaError("Com a multa do art. 523 ('Pagou em 15 dias' = Não ou Parcial) houve intimação para "
                                      "pagamento: preencha a 'Data da Intimação p/ Pagamento'.")
    if not 0 < p.proporcao_honorarios <= 1 or not 0 <= p.proporcao_custas <= 1:
        raise EntradaSucumbenciaError("'Proporção Honorários (%)' deve estar entre 0% (exclusive) e 100%, e "
                                      "'Proporção Custas (%)' entre 0% e 100%.")


# ---------------------------------------------------------------------------
# Cálculo (núcleo sem leitura de arquivos)
# ---------------------------------------------------------------------------
def calcular_honorarios(p: ParametrosSucumbencia, fatores: Fatores, data_fim=None) -> Honorarios:
    """Honorários de sucumbência devidos à parte adversa.

    - Percentual: sobre o valor da causa corrigido desde o ajuizamento (art. 85, §2º, CPC;
      Súmula 14 do STJ), com a majoração recursal somada ao percentual (art. 85, §11).
    - Fixos (art. 85, §8º): corrigidos desde a sentença que os arbitrou.
    - Juros: a partir do trânsito ou da intimação para pagamento, conforme o parâmetro. Se a
      data ainda não ocorreu, só correção (fator_correcao_monetaria_pura).
    `data_fim` (padrão: data do cálculo) permite apurar o valor na data de um pagamento parcial.
    """
    data_fim = p.data_calculo if data_fim is None else data_fim
    juros = p.juros_ativos_em(data_fim)
    fixos = p.honorarios_fixos > 0
    base = p.honorarios_fixos if fixos else p.valor_causa
    d_ini = p.data_sentenca if fixos else p.data_propositura
    perc_total = 1.0 if fixos else p.perc_honorarios + p.majoracao_recursal
    if juros:
        f_cm, f_jur = fatores.atualizar(p.regra, d_ini, p.data_juros_honorarios, data_fim)
    else:
        f_cm, f_jur = fatores.correcao_pura(p.regra, d_ini, data_fim), 0.0
    principal = base * f_cm * perc_total * p.proporcao_honorarios
    log.info("modulo=sucumbencia evento=honorarios data_fim=%s base=%s fator_cm=%.7f fator_juros=%.6f perc_total=%.4f proporcao=%.4f juros=%s",
             data_fim.date(), "FIXOS" if fixos else "VALOR_DA_CAUSA", f_cm, f_jur, perc_total, p.proporcao_honorarios, juros)
    return Honorarios(fixos=fixos, base=base, data_inicio_correcao=d_ini, perc_fixado=p.perc_honorarios,
                      majoracao=p.majoracao_recursal, perc_total=perc_total, proporcao=p.proporcao_honorarios,
                      fator_cm=f_cm, fator_juros=f_jur, principal=principal, juros=principal * f_jur)


def calcular_custas(p: ParametrosSucumbencia, df_custas: pd.DataFrame, fatores: Fatores,
                    data_fim=None) -> tuple[list[ItemCusta], list[ItemCusta]]:
    """Separa e atualiza as custas da cliente e as custas da parte adversa a reembolsar.

    - Custas da cliente: só correção (ninguém deve juros a ela sobre esse valor).
    - Custas da parte adversa (art. 82, §2º, CPC): correção desde o desembolso e juros pelo
      mesmo termo dos honorários (se 'Juros sobre Custas' = Sim), aplicada a 'Proporção Custas (%)'.
    Com `data_fim`, só entram as custas desembolsadas até essa data.
    """
    data_fim = p.data_calculo if data_fim is None else data_fim
    juros = p.juros_sobre_custas and p.juros_ativos_em(data_fim)
    cliente, adversa = [], []
    for _, r in df_custas.iterrows():
        desc = str(r.get("Descrição", ""))
        d = r["Data Desembolso"]
        if d > data_fim:
            continue
        v = float(r["Valor Histórico"])
        e_adversa = MARCADOR_CUSTA_ADVERSA in desc.upper()
        d_jur = max(p.data_juros_honorarios, d) if (e_adversa and juros) else pd.NaT
        f_cm, f_jur = fatores.custas(d, d_jur, data_fim)
        if pd.isna(d_jur):
            f_jur = 0.0
        prop = p.proporcao_custas if e_adversa else 1.0
        item = ItemCusta(str(r.get("ID / Folha", "")), desc, d, v, f_cm, f_jur, prop, v * f_cm * (1 + f_jur) * prop)
        (adversa if e_adversa else cliente).append(item)
    return cliente, adversa


def _data_juros_pedido(p: ParametrosSucumbencia, linha, data_valor):
    if pd.notna(linha.get("Data Juros", pd.NaT)):
        return linha["Data Juros"]
    for chave, data in p.datas_termo_pedidos.items():
        if chave in p.termo_juros_pedidos:
            return data
    return data_valor  # 'Desembolso': juros desde a data de cada item, como no modo 1


def calcular_pedidos(p: ParametrosSucumbencia, df_pedidos: pd.DataFrame, fatores: Fatores) -> list[ItemPedido]:
    """Atualiza os pedidos não acolhidos pela regra de cada linha (só para informação)."""
    itens = []
    for _, r in df_pedidos.iterrows():
        regra = _regra(r.get("Regra", "")) or p.regra
        d = r["_data"]
        d_jur = _data_juros_pedido(p, r, d)
        f_cm, f_jur = fatores.atualizar(regra, d, d_jur, p.data_calculo)
        v = float(r["_valor"])
        itens.append(ItemPedido(str(r.get("ID / Folha", "")), str(r.get("Descrição", "")), d, v, regra, d_jur,
                                f_cm, f_jur, v * f_cm * (1 + f_jur)))
    return itens


def _deltas(fator_t1: tuple[float, float], fator_t2: tuple[float, float], selic_unica: bool) -> tuple[float, float]:
    """Variação de correção e de juros entre duas datas, a partir de fatores com a mesma base.

    Mesmo critério da conta gráfica do modo 1 (avancar_tempo_cg): o mês da data-base não é contado
    duas vezes, e os juros são simples sobre o capital corrigido. Na Selic pura (R2), a Selic é
    índice único de correção e juros e entra toda no fator de correção.
    """
    (cm1, j1), (cm2, j2) = fator_t1, fator_t2
    if selic_unica:
        return ((1 + j2) / (1 + j1) if (1 + j1) > 0 else 1.0), 0.0
    return (cm2 / cm1 if cm1 > 0 else 1.0), j2 - j1


def _saldo_apos_pagamento(p: ParametrosSucumbencia, df_custas: pd.DataFrame, fatores: Fatores,
                          custas_adversa_hoje: list[ItemCusta]) -> Cumprimento523:
    """Pagamento parcial: apura a dívida na data, imputa (art. 354 CC) e atualiza o saldo até hoje."""
    d, hoje, pago = p.data_pago_parcial, p.data_calculo, p.valor_pago_parcial
    hon_d = calcular_honorarios(p, fatores, d)
    _, adv_d = calcular_custas(p, df_custas, fatores, d)
    # Dois grupos, cada um com o seu índice: honorários (regra escolhida) e custas [ADVERSA] (critério das custas).
    principal_custas = sum(c.valor_historico * c.fator_cm * c.proporcao for c in adv_d)
    grupos = {"HON": [hon_d.principal, hon_d.juros],
              "CUSTAS": [principal_custas, sum(c.valor_atualizado for c in adv_d) - principal_custas]}
    princ_d, juros_d = sum(g[0] for g in grupos.values()), sum(g[1] for g in grupos.values())

    juros_abatidos = min(pago, juros_d)
    principal_abatido = min(pago - juros_abatidos, princ_d)
    excesso = pago - juros_abatidos - principal_abatido
    for g in grupos.values():
        g[1] *= (1 - juros_abatidos / juros_d) if juros_d > 0 else 0.0
        g[0] *= (1 - principal_abatido / princ_d) if princ_d > 0 else 0.0

    # Atualização do saldo da data do pagamento até hoje. Os juros só correm se o termo já ocorreu.
    # Os fatores da data-base (d) e de hoje usam o mesmo termo de juros, para o delta ficar correto.
    d_jur = max(d, p.data_juros_honorarios) if p.juros_iniciados else pd.NaT
    if pd.notna(d_jur):
        selic_unica = p.regra == "R2" and not p.is_fazenda
        hon_delta = _deltas(fatores.atualizar(p.regra, d, d_jur, d), fatores.atualizar(p.regra, d, d_jur, hoje), selic_unica)
    else:
        hon_delta = (fatores.correcao_pura(p.regra, d, hoje) / fatores.correcao_pura(p.regra, d, d), 0.0)
    if pd.notna(d_jur) and p.juros_sobre_custas:
        custas_delta = _deltas(fatores.custas(d, d_jur, d), fatores.custas(d, d_jur, hoje), False)
    else:
        custas_delta = (fatores.custas(d, pd.NaT, hoje)[0] / fatores.custas(d, pd.NaT, d)[0], 0.0)
    for nome, (f_cm, f_jur) in (("HON", hon_delta), ("CUSTAS", custas_delta)):
        g = grupos[nome]
        g[0] *= f_cm
        g[1] = g[1] * f_cm + g[0] * f_jur
    custas_posteriores = sum(c.valor_atualizado for c in custas_adversa_hoje if c.data > d)
    base = sum(g[0] + g[1] for g in grupos.values()) + custas_posteriores

    # O valor pago é desembolso efetivo da cliente: entra na perda, corrigido (como as custas dela).
    pago_corrigido = pago * fatores.custas(d, pd.NaT, hoje)[0] / fatores.custas(d, pd.NaT, d)[0]
    log.info("modulo=sucumbencia evento=pagamento_parcial_523 data=%s devido_principal=%.2f devido_juros=%.2f pago=%.2f "
             "juros_abatidos=%.2f principal_abatido=%.2f excesso=%.2f saldo_hoje=%.2f",
             d.date(), princ_d, juros_d, pago, juros_abatidos, principal_abatido, excesso, base)
    return Cumprimento523(STATUS_523_PARCIAL, base, base * PERCENTUAL_MULTA_523, base * PERCENTUAL_HONORARIOS_523,
                          data_pagamento=d, valor_pago=pago, valor_pago_corrigido=pago_corrigido,
                          devido_principal_na_data=princ_d, devido_juros_na_data=juros_d,
                          juros_abatidos=juros_abatidos, principal_abatido=principal_abatido, excesso=excesso)


def calcular_cumprimento(p: ParametrosSucumbencia, df_custas: pd.DataFrame, fatores: Fatores,
                         honorarios: Honorarios, custas_adversa: list[ItemCusta]) -> Cumprimento523 | None:
    """Art. 523, §1º, CPC contra a cliente: multa e honorários de 10% se não pagou em 15 dias."""
    if p.status_523 == STATUS_523_NAO:
        base = round(honorarios.total, 2) + sum(c.valor_atualizado for c in custas_adversa)
        log.info("modulo=sucumbencia evento=art523 status=NAO base=%.2f", base)
        return Cumprimento523(STATUS_523_NAO, base, base * PERCENTUAL_MULTA_523, base * PERCENTUAL_HONORARIOS_523)
    if p.status_523 == STATUS_523_PARCIAL:
        return _saldo_apos_pagamento(p, df_custas, fatores, custas_adversa)
    return None


def calcular(p: ParametrosSucumbencia, df_pedidos: pd.DataFrame, df_custas: pd.DataFrame, fatores: Fatores) -> ResultadoSucumbencia:
    """Calcula os blocos do laudo: desembolso, devido à parte adversa (com art. 523) e pretensão."""
    custas_cliente, custas_adversa = calcular_custas(p, df_custas, fatores)
    honorarios = calcular_honorarios(p, fatores)
    return ResultadoSucumbencia(params=p, honorarios=honorarios, custas_cliente=custas_cliente,
                                custas_adversa=custas_adversa, pedidos=calcular_pedidos(p, df_pedidos, fatores),
                                cumprimento=calcular_cumprimento(p, df_custas, fatores, honorarios, custas_adversa))


# ---------------------------------------------------------------------------
# Laudo (Excel + PDF)
# ---------------------------------------------------------------------------
def _fmt_data(d) -> str:
    return d.strftime(FORMATO_DATA) if pd.notna(d) else "-"


def _texto_juros(res: ResultadoSucumbencia) -> str:
    p = res.params
    artigo, termo = ("o", "trânsito em julgado") if p.termo_juros_honorarios == TERMO_TRANSITO else ("a", "intimação para pagamento")
    d = p.data_juros_honorarios
    if pd.isna(d):
        return f"Não iniciados: {artigo} {termo} ainda não ocorreu (data não informada). Cálculo só com correção monetária."
    if d > p.data_calculo:
        return f"Não iniciados: {artigo} {termo} ({_fmt_data(d)}) é posterior à data do cálculo. Só correção monetária."
    return f"A partir d{artigo} {termo} ({_fmt_data(d)})."


def _texto_exigibilidade(res: ResultadoSucumbencia) -> str:
    if not res.params.jg_cliente:
        return "Exigível (cliente sem justiça gratuita)."
    fim = res.fim_suspensao_jg
    prazo = f"até {_fmt_data(fim)}" if pd.notna(fim) else f"por {ANOS_SUSPENSAO_JG} anos após o trânsito em julgado (ainda não ocorrido)"
    return (f"SUSPENSA {prazo} (art. 98, §3º, CPC). Só pode ser cobrada se a parte adversa provar, nesse prazo, "
            "que deixou de existir a insuficiência de recursos.")


class _Planilha:
    """Auxiliar de formatação do laudo (mesmo padrão visual dos demais laudos do Nash)."""
    COLUNAS = 8

    def __init__(self, ws):
        self.ws, self.linha, self.n_secao = ws, 1, 0
        self.f_titulo = Font(name="Arial", size=14, bold=True, color="FFFFFF")
        self.f_negrito = Font(name="Arial", size=11, bold=True)
        self.fundo_titulo = PatternFill(start_color="7F1D1D", end_color="7F1D1D", fill_type="solid")
        self.fundo_cinza = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
        self.fundo_info = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
        lado = Side(style="thin")
        self.borda = Border(left=lado, right=lado, top=lado, bottom=lado)

    def faixa(self, texto, fundo=None, fonte=None, altura=None):
        ws, n = self.ws, self.linha
        ws.merge_cells(start_row=n, start_column=1, end_row=n, end_column=self.COLUNAS)
        c = ws.cell(row=n, column=1, value=texto)
        c.font = fonte or self.f_negrito
        c.alignment = Alignment(wrap_text=True, vertical="center")
        if fundo:
            c.fill = fundo
        if altura:
            ws.row_dimensions[n].height = altura
        self.linha += 1

    def secao(self, titulo, fundo):
        """Título de seção numerado em sequência (seções opcionais, como a do art. 523, não deixam lacuna)."""
        self.n_secao += 1
        self.faixa(f"{self.n_secao}. {titulo}", fundo)

    def par(self, rotulo, valor):
        self.ws.cell(row=self.linha, column=1, value=rotulo).font = self.f_negrito
        self.ws.merge_cells(start_row=self.linha, start_column=2, end_row=self.linha, end_column=self.COLUNAS)
        self.ws.cell(row=self.linha, column=2, value=valor).alignment = Alignment(wrap_text=True)
        self.linha += 1

    def cabecalho(self, titulos):
        for i, t in enumerate(titulos, 1):
            c = self.ws.cell(row=self.linha, column=i, value=t)
            c.font, c.border, c.fill = self.f_negrito, self.borda, self.fundo_cinza
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        self.linha += 1

    def linha_tabela(self, valores, formatos):
        for i, (v, fmt) in enumerate(zip(valores, formatos), 1):
            c = self.ws.cell(row=self.linha, column=i, value=v)
            c.border = self.borda
            if fmt:
                c.number_format = fmt
        self.linha += 1

    def total(self, rotulo, valor, destaque=False):
        n = self.linha
        self.ws.merge_cells(start_row=n, start_column=1, end_row=n, end_column=self.COLUNAS - 1)
        c = self.ws.cell(row=n, column=1, value=rotulo)
        c.font, c.alignment, c.fill = self.f_negrito, Alignment(horizontal="right"), self.fundo_cinza
        v = self.ws.cell(row=n, column=self.COLUNAS, value=round(valor, 2))
        v.number_format, v.font, v.fill = FORMATO_MOEDA, self.f_negrito, self.fundo_cinza
        if destaque:
            v.font = Font(name="Arial", size=12, bold=True, color="7F1D1D")
        for i in range(1, self.COLUNAS + 1):
            self.ws.cell(row=n, column=i).border = self.borda
        self.linha += 1

    def pular(self, n=1):
        self.linha += n


def _secao_honorarios(pl: _Planilha, res: ResultadoSucumbencia):
    h = res.honorarios
    pl.secao("HONORÁRIOS DE SUCUMBÊNCIA DEVIDOS À PARTE ADVERSA (art. 85, CPC)", pl.fundo_cinza)
    pl.cabecalho(["Base", "Início da correção", "Valor base", "Fator de atualização", "Percentual",
                  "Proporção", "Juros de mora (%)", "Total"])
    if h.fixos:
        rotulo, perc = "Fixos (art. 85, §8º)", "Fixo"
    else:
        rotulo = "Valor da causa (Súm. 14 STJ)"
        perc = f"{h.perc_fixado * 100:g}%" + (f" + {h.majoracao * 100:g}% (recursal) = {h.perc_total * 100:g}%" if h.majoracao > 0 else "")
    pl.linha_tabela([rotulo, _fmt_data(h.data_inicio_correcao), h.base, h.fator_cm, perc, h.proporcao, h.fator_juros, round(h.total, 2)],
                    [None, None, FORMATO_MOEDA, CASAS_FATOR, None, FORMATO_PERCENTUAL, FORMATO_PERCENTUAL, FORMATO_MOEDA])
    pl.par("Juros de mora:", _texto_juros(res))
    pl.par("Regra de atualização:", f"{res.params.regra}" + (" (Fazenda Pública: EC 113/2021)" if res.params.is_fazenda else ""))
    if res.params.desfecho == DESFECHO_EXTINCAO_PARCIAL:
        pl.par("Extinção parcial:", "A proporção indica a parcela do valor da causa atribuível ao réu excluído do processo.")
    pl.total("Total de honorários de sucumbência:", h.total)
    pl.pular()


def _secao_custas(pl: _Planilha, titulo, itens: list[ItemCusta], rotulo_total, com_juros):
    pl.secao(titulo, pl.fundo_cinza)
    pl.cabecalho(["ID / Folha", "Descrição", "Data", "Valor histórico", "Fator de correção",
                  "Juros de mora (%)" if com_juros else "Juros", "Proporção", "Atualizado"])
    for c in itens:
        pl.linha_tabela([c.id_folha, c.descricao, _fmt_data(c.data), c.valor_historico, c.fator_cm,
                         c.fator_juros if com_juros else "-", c.proporcao, round(c.valor_atualizado, 2)],
                        [None, None, None, FORMATO_MOEDA, CASAS_FATOR, FORMATO_PERCENTUAL if com_juros else None,
                         FORMATO_PERCENTUAL, FORMATO_MOEDA])
    if not itens:
        pl.faixa("Nenhum lançamento.")
    pl.total(rotulo_total, sum(c.valor_atualizado for c in itens))
    pl.pular()


def _secao_cumprimento(pl: _Planilha, res: ResultadoSucumbencia):
    c = res.cumprimento
    if c is None:
        return
    pl.secao("CUMPRIMENTO DE SENTENÇA: ART. 523, §1º, CPC (sem pagamento voluntário em 15 dias)", pl.fundo_cinza)
    if c.status == STATUS_523_PARCIAL:
        pl.par("Critério:", "Dívida apurada na data do pagamento; valor pago imputado primeiro nos juros e depois no capital "
                            "(art. 354 CC); saldo restante atualizado até hoje. Multa e honorários de 10% sobre esse saldo.")
        pl.total(f"Devido em {_fmt_data(c.data_pagamento)}: capital", c.devido_principal_na_data)
        pl.total(f"Devido em {_fmt_data(c.data_pagamento)}: juros", c.devido_juros_na_data)
        pl.total(f"(-) Pagamento parcial em {_fmt_data(c.data_pagamento)}", c.valor_pago)
        pl.total("    imputado nos juros", c.juros_abatidos)
        pl.total("    imputado no capital", c.principal_abatido)
        if c.excesso > 0:
            pl.total("    excesso pago (a restituir à cliente)", c.excesso)
        pl.total("Saldo restante atualizado até hoje (base do art. 523)", c.base)
    else:
        pl.total("Base: honorários + custas a reembolsar, atualizados até hoje", c.base)
    pl.total(f"(+) Multa de {PERCENTUAL_MULTA_523 * 100:g}% (art. 523, §1º, CPC)", c.multa)
    pl.total(f"(+) Honorários de {PERCENTUAL_HONORARIOS_523 * 100:g}% (art. 523, §1º, CPC)", c.honorarios)
    pl.pular()


def _secao_resumo(pl: _Planilha, res: ResultadoSucumbencia):
    pl.secao("RESUMO DO PREJUÍZO", pl.fundo_cinza)
    parcial = res.params.desfecho == DESFECHO_EXTINCAO_PARCIAL
    rot_custas = ("(a) Custas pagas pela cliente: não contadas (o processo prossegue e elas podem ser recuperadas ao final)"
                  if parcial else "(a) Desembolso efetivo: custas pagas pela cliente, atualizadas")
    pl.total(rot_custas, res.custas_cliente_na_perda)
    if res.pago_parcial_na_perda > 0:
        pl.total("(a) Desembolso efetivo: pagamento parcial à parte adversa, corrigido", res.pago_parcial_na_perda)
    rot_devido = "(b) Devido à parte adversa: " + ("saldo restante + art. 523" if res.cumprimento and res.cumprimento.status == STATUS_523_PARCIAL
                                                  else "honorários + custas a reembolsar" + (" + art. 523" if res.cumprimento else ""))
    pl.total(rot_devido, res.devido_parte_adversa)
    pl.par("Exigibilidade de (b):", _texto_exigibilidade(res))
    pl.total("PREJUÍZO EXIGÍVEL HOJE: (a) + (b) exigível", res.perda_exigivel, destaque=True)
    if res.params.jg_cliente:
        pl.total("Valores com exigibilidade suspensa (justiça gratuita)", res.perda_suspensa)
    pl.pular()


def _secao_pretensao(pl: _Planilha, res: ResultadoSucumbencia):
    pl.secao("INFORMATIVO: PRETENSÃO NÃO ACOLHIDA (fora do total, por não ser desembolso)", pl.fundo_info)
    pl.cabecalho(["ID / Folha", "Descrição", "Data", "Valor pedido", "Regra", "Fator de atualização",
                  "Juros (%)", "Atualizado"])
    for i in res.pedidos:
        pl.linha_tabela([i.id_folha, i.descricao, _fmt_data(i.data), i.valor, i.regra, i.fator_cm, i.fator_juros,
                         round(i.valor_atualizado, 2)],
                        [None, None, None, FORMATO_MOEDA, None, CASAS_FATOR, FORMATO_PERCENTUAL, FORMATO_MOEDA])
    if not res.pedidos:
        pl.faixa("Nenhum pedido lançado na Aba 2.")
    pl.total("Pretensão não acolhida, atualizada (informativo):", res.pretensao_nao_acolhida)
    pl.pular()


def gerar_laudo(res: ResultadoSucumbencia, arquivo_saida: Path, versao: str, run_id: str, hash_entrada: str) -> Path:
    """Grava o laudo em Excel em `arquivo_saida` e devolve o caminho."""
    wb = Workbook()
    ws = wb.active
    ws.title = NOME_ABA_LAUDO
    pl = _Planilha(ws)
    p = res.params

    pl.faixa("DEMONSTRATIVO DE SUCUMBÊNCIA DO CLIENTE - NASH SYSTEM", pl.fundo_titulo, pl.f_titulo, altura=22)
    pl.faixa(f"Gerado pelo Nash System v{versao} em {pd.Timestamp.today().strftime('%d/%m/%Y às %H:%M')} | "
             f"Execução {run_id} | SHA-256 da entrada: {hash_entrada}", fonte=Font(name="Arial", size=8, italic=True))
    pl.faixa("Documento de controle interno e de prestação de contas à cliente.", fonte=Font(name="Arial", size=9, italic=True, color="7F1D1D"))
    pl.pular()
    pl.par("Processo:", p.processo)
    pl.par("Desfecho:", FUNDAMENTO_DESFECHO[p.desfecho])
    pl.par("Data do cálculo:", _fmt_data(p.data_calculo))
    pl.par("Trânsito em julgado:", _fmt_data(p.data_transito))
    pl.par("Justiça gratuita da cliente:", "Sim" if p.jg_cliente else "Não")
    pl.pular()

    _secao_honorarios(pl, res)
    titulo_adversa = ("CUSTAS DA PARTE ADVERSA A REEMBOLSAR (art. 82, §2º, CPC) - linhas [ADVERSA] da Aba 3"
                      + ("" if p.juros_sobre_custas else " - sem juros (opção 'Juros sobre Custas' = Não)"))
    _secao_custas(pl, titulo_adversa, res.custas_adversa, "Total de custas a reembolsar:", com_juros=True)
    _secao_custas(pl, "CUSTAS PAGAS PELA CLIENTE (só correção monetária)", res.custas_cliente,
                  "Total de custas pagas pela cliente, atualizadas:", com_juros=False)
    _secao_cumprimento(pl, res)
    _secao_resumo(pl, res)
    _secao_pretensao(pl, res)

    for col, largura in zip("ABCDEFGH", (30, 30, 14, 16, 18, 16, 14, 18)):
        ws.column_dimensions[col].width = largura
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToHeight = 0

    arquivo_saida = Path(arquivo_saida)
    wb.save(str(arquivo_saida))
    return arquivo_saida


# ---------------------------------------------------------------------------
# Orquestração (chamada pelo nash.executar_nash)
# ---------------------------------------------------------------------------
def sha256_arquivo(caminho) -> str:
    h = hashlib.sha256()
    with open(caminho, "rb") as f:
        for bloco in iter(lambda: f.read(1 << 16), b""):
            h.update(bloco)
    return h.hexdigest()


def _datas_para_bcb(p: ParametrosSucumbencia, df_pedidos: pd.DataFrame, df_custas: pd.DataFrame):
    datas = [p.data_propositura, p.data_sentenca, p.data_juros_honorarios]
    datas += list(df_pedidos["_data"]) if not df_pedidos.empty else []
    datas += list(df_custas["Data Desembolso"]) if not df_custas.empty else []
    validas = [d for d in datas if pd.notna(d)]
    return min(validas) if validas else pd.NaT


def resumo_para_analytics(res: ResultadoSucumbencia) -> dict:
    """Dicionário devolvido à interface. Créditos, custas a recuperar e honorários a receber são
    zero: nada disso é recebível pelo escritório neste modo."""
    # float() nativo: o resultado vai para JSON (analytics_nash) e não pode levar tipos do numpy.
    return {
        "proporcao": 0.0,
        "nivel": "NORMAL",
        "mensagem": "",
        "total_creditos_atualizado": 0.0,
        "total_custas_atualizado": 0.0,
        "total_honorarios_atualizado": 0.0,
        "valor_evitado_analytics": 0.0,
        "resultado": res.params.desfecho,
        "perda_sucumbencia": float(res.perda_exigivel),
        "perda_suspensa": float(round(res.perda_suspensa, 2)),
        "pretensao_nao_acolhida": float(res.pretensao_nao_acolhida),
        "honorarios_parte_adversa": float(round(res.honorarios.total, 2)),
        "custas_parte_adversa": float(res.total_custas_adversa),
        "custas_cliente": float(res.total_custas_cliente),
        "acrescimos_art_523": float(round(res.cumprimento.acrescimos, 2)) if res.cumprimento else 0.0,
        "pagamento_parcial_corrigido": float(res.pago_parcial_na_perda),
    }


def executar(xls, get_param: Callable, caminho_entrada, arquivo_saida, tabela_tjmg, motor, data_calculo) -> dict:
    """Executa o modo sucumbência de ponta a ponta: lê, calcula, gera o laudo e devolve o resumo.

    `motor` é o módulo nash (passado por quem chama, para evitar import circular).
    """
    run_id = uuid.uuid4().hex[:12]
    hash_entrada = sha256_arquivo(caminho_entrada)
    log.info("modulo=sucumbencia run_id=%s evento=inicio versao=%s arquivo=%s sha256=%s",
             run_id, motor.__version__, Path(caminho_entrada).name, hash_entrada)

    df_pedidos = ler_pedidos(xls, motor)
    df_custas = ler_custas(xls, motor)
    params = ler_parametros(get_param, motor, df_pedidos, data_calculo)
    log.info("modulo=sucumbencia run_id=%s evento=parametros desfecho=%s regra=%s termo_juros=%s juros_iniciados=%s "
             "jg_cliente=%s fazenda=%s perc=%.4f majoracao=%.4f fixos=%s prop_hon=%.4f prop_custas=%.4f",
             run_id, params.desfecho, params.regra, params.termo_juros_honorarios, params.juros_iniciados,
             params.jg_cliente, params.is_fazenda, params.perc_honorarios, params.majoracao_recursal,
             params.honorarios_fixos > 0, params.proporcao_honorarios, params.proporcao_custas)

    df_bcb = motor.TaxasBCBSobDemanda(_datas_para_bcb(params, df_pedidos, df_custas))
    fatores = Fatores(motor=motor, tabela_tjmg=tabela_tjmg, df_bcb=df_bcb, is_fazenda=params.is_fazenda)
    resultado = calcular(params, df_pedidos, df_custas, fatores)
    df_bcb.registrar_se_nao_usado()

    caminho = gerar_laudo(resultado, Path(arquivo_saida), motor.__version__, run_id, hash_entrada)
    log.info("modulo=sucumbencia run_id=%s evento=laudo_gerado arquivo=%s sha256=%s perda_exigivel=%.2f perda_suspensa=%.2f "
             "pretensao=%.2f resultado=ok", run_id, caminho.name, sha256_arquivo(caminho), resultado.perda_exigivel,
             resultado.perda_suspensa, resultado.pretensao_nao_acolhida)
    motor.converter_para_pdf(caminho)
    return resumo_para_analytics(resultado)
