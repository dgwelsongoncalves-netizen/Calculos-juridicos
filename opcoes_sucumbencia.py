"""Nomes de campos e opções do modo 4 (sucumbência do cliente).

Ficam num arquivo próprio, sem dependências, para que a interface (interface_v3.py) e o motor
(sucumbencia.py) usem exatamente os mesmos textos. A interface importa só este arquivo, e não o
sucumbencia.py, para não carregar o pandas na abertura do programa.
"""

# Campo da aba 'Parametros' que identifica o modo de cálculo escolhido na tela.
CAMPO_MODO = "Modo de Cálculo"
MODO_SUCUMBENCIA = "SUCUMBENCIA_CLIENTE"

CAMPO_DESFECHO = "Desfecho"
CAMPO_JUROS_HONORARIOS = "Juros Honorários a partir de"
CAMPO_DATA_INTIMACAO = "Data Intimação Pagamento"
CAMPO_MAJORACAO = "Majoração Recursal (%)"
CAMPO_REGRA = "Regra Sucumbência"
CAMPO_JG_CLIENTE = "JG do Cliente"

DESFECHO_IMPROCEDENCIA = "IMPROCEDENCIA"
DESFECHO_EXTINCAO_TOTAL = "EXTINCAO_TOTAL"
DESFECHO_EXTINCAO_PARCIAL = "EXTINCAO_PARCIAL"
# Rótulo exibido na tela -> código gravado nos indicadores.
OPCOES_DESFECHO = {
    "Improcedência": DESFECHO_IMPROCEDENCIA,
    "Extinção sem mérito (total)": DESFECHO_EXTINCAO_TOTAL,
    "Extinção sem mérito (parcial)": DESFECHO_EXTINCAO_PARCIAL,
}

TERMO_TRANSITO = "TRANSITO"
TERMO_INTIMACAO = "INTIMACAO"
OPCOES_JUROS_HONORARIOS = {
    "Trânsito em julgado": TERMO_TRANSITO,
    "Intimação para pagamento": TERMO_INTIMACAO,
}

OPCOES_JG_CLIENTE = ("Não", "Sim")

# Marcador, na descrição da Aba 3, das custas que a parte adversa adiantou e a cliente deve
# reembolsar (art. 82, §2º, CPC). Mesma convenção do marcador [SUNK].
MARCADOR_CUSTA_ADVERSA = "[ADVERSA]"
