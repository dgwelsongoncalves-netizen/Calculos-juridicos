# 0002 — Adotar `Decimal` nos valores monetários e dividir o `nash.py`

- **Situação:** aceita, a implementar
- **Data:** 2026-12-04

## Contexto

1. **Precisão.** O motor faz as contas em `float` (ponto flutuante binário). O `float` não
   representa exatamente valores como 0,10 ou 464,64. Em cadeias longas de multiplicação (fatores
   mensais acumulados por anos), os erros de arredondamento se somam. Hoje isso é compensado com
   `round(..., 2)` no fim, mas o arredondamento não segue uma regra declarada, e dois caminhos de
   cálculo para o mesmo valor podem divergir em um centavo.
2. **Tamanho.** O `nash.py` tem cerca de 1.900 linhas, e a função `executar_nash` tem cerca de
   800, com funções internas que compartilham variáveis. As correções recentes (v4.6.4 a
   v4.6.7) foram, em boa parte, efeitos colaterais entre trechos dessa função. Um revisor
   externo não consegue entendê-la em poucas horas.

## Decisão

### Parte A — `decimal.Decimal` para dinheiro

- Valores em reais e fatores passam a ser `Decimal`, com o contexto definido num único lugar
  (precisão e regra de arredondamento, por exemplo `ROUND_HALF_EVEN` ou `ROUND_HALF_UP`, a
  definir e justificar).
- O arredondamento para centavos acontece em pontos declarados (por item, por subtotal ou só no
  total), documentados no laudo.
- A leitura das planilhas converte texto e número para `Decimal` sem passar por `float`.
- A pandas e as séries do BCB podem continuar em `float` na leitura. A conversão para `Decimal`
  acontece na fronteira do motor.

### Parte B — divisão em módulos, em etapas pequenas

Estrutura proposta:

| Módulo | Responsabilidade |
|---|---|
| `nash/indices.py` | Carregar a tabela TJMG e as séries do BCB (com cache) |
| `nash/regras.py` | Regras R1 a R7, Fazenda Pública e correção pura |
| `nash/entrada.py` | Ler e validar a planilha de entrada |
| `nash/modos/sentenca.py`, `acordo.py`, `sucumbencia.py` | Um módulo por modo de cálculo |
| `nash/conta_grafica.py` | Imputação de pagamentos (art. 354 CC) |
| `nash/laudos/*.py` | Geração dos laudos (Excel e PDF) |
| `nash/__init__.py` | Mantém `executar_nash` e os nomes públicos atuais, para não quebrar a interface |

Regras para a divisão:

1. Uma extração por versão, com a suíte de testes e a comparação de laudos (o mesmo método das
   v4.6.6 e v4.6.7) provando resultado idêntico.
2. Primeiro dividir, depois trocar `float` por `Decimal`. Fazer as duas coisas juntas impede
   saber qual delas causou uma diferença.
3. Funções novas recebem dados e devolvem resultados, sem ler globais. O `sucumbencia.py`
   (decisão 0001) já segue esse padrão.

## Motivo

A precisão decimal é o ganho real que se busca quando se pensa em "código de nível mais baixo"
(ver decisão 0003). E a divisão é pré-requisito para qualquer mudança maior, inclusive uma
eventual migração do motor.

## Consequências

- O `Decimal` é mais lento que o `float`. No volume do Nash (dezenas de operações por laudo),
  isso não faz diferença perceptível.
- Laudos recalculados após a troca podem diferir em centavos dos antigos. A diferença deve ser
  medida e registrada no CHANGELOG da versão.
