# 0001 — Sucumbência do cliente em módulo próprio

- **Situação:** aceita e implementada na v4.7.0
- **Data:** 2026-12-04

## Contexto

O escritório precisava registrar o custo de uma derrota no polo ativo, quando o pedido é julgado
improcedente ou o processo é extinto sem resolução de mérito (no todo ou em relação a um dos
réus). O Nash calculava apenas o que a cliente tem a receber. Nos indicadores, aparecia só o
lado do êxito.

O `nash.py` tem cerca de 1.900 linhas, e a função `executar_nash` tem cerca de 800. Dentro dela,
as variáveis são compartilhadas por todo o fluxo: uma alteração num trecho pode mudar o
resultado de outro sem que isso apareça. Acrescentar mais um caminho de cálculo ali aumentaria
esse risco.

## Decisão

1. O cálculo fica num arquivo próprio, `sucumbencia.py`. O `nash.py` ganha apenas um desvio no
   início de `executar_nash`: se a planilha tiver `Modo de Cálculo = SUCUMBENCIA_CLIENTE`, o
   cálculo segue para `sucumbencia.executar` e termina lá.
2. O `sucumbencia.py` não importa o `nash.py`. Recebe o módulo do motor como parâmetro
   (`motor`). Assim não há import circular, e funciona também quando o `nash.py` roda como
   programa (`python nash.py entrada saida`). Nesse caso, um `import nash` criaria uma segunda
   cópia do módulo, sem o pandas carregado.
3. O núcleo do cálculo (`calcular`) recebe os dados já lidos e um objeto `Fatores` com as três
   funções de índice de que precisa. Não lê arquivos nem escreve laudos. Isso permite testar o
   cálculo sem planilha e é o formato que a decisão 0002 propõe para o resto do motor.
4. Os índices e as regras R1 a R7 são reaproveitados do `nash.py` sem nenhuma alteração.
5. O modo vale só para a cliente no polo ativo. A derrota do réu já é a condenação que o modo 1
   calcula, e o tratamento do polo passivo é específico.

## Critérios jurídicos adotados

- Honorários sobre o valor da causa corrigido desde o ajuizamento (art. 85, §2º, CPC;
  Súmula 14 do STJ), ou honorários fixos corrigidos desde a sentença (art. 85, §8º, CPC).
- Majoração recursal somada ao percentual, com teto de 20% (art. 85, §11, CPC).
- Juros de mora sobre honorários e sobre custas a reembolsar: a partir do trânsito em julgado
  ou da intimação para pagamento, escolhido caso a caso. Se a data escolhida ainda não ocorreu
  (por exemplo, para avaliar se vale recorrer), o cálculo sai sem juros, e o laudo diz isso
  expressamente.
- Atualização com juros: usa a mesma função que o modo 1 aplica a cada item da Aba 2, pela regra
  escolhida, para o resultado ser coerente com o restante do Nash. Sem juros, usa
  `fator_correcao_monetaria_pura`. Nas regras com Selic (R2, R3 e R5), a Selic incorpora
  correção e juros a partir do termo dos juros. Por isso o fator de atualização muda de natureza
  quando os juros começam.
- Justiça gratuita da cliente: os valores devidos à parte adversa ficam com a exigibilidade
  suspensa por 5 anos após o trânsito (art. 98, §3º, CPC). Aparecem no laudo e nos indicadores
  como "suspensos", separados da perda exigível.
- Custas da parte adversa a reembolsar (art. 82, §2º, CPC): marcadas com `[ADVERSA]` na Aba 3,
  na mesma convenção do `[SUNK]`.
- Pretensão não acolhida: atualizada só como informação, fora do total. Não é desembolso.
- Art. 523, §1º, CPC contra a cliente (v4.7.1): multa e honorários de 10% sobre o devido. No
  pagamento parcial, o critério é o mesmo do modo 1 (v4.6.7): dívida apurada na data, valor pago
  imputado primeiro nos juros (art. 354 CC), saldo atualizado até hoje com os fatores tomados a
  partir da data do pagamento, como faz a conta gráfica do modo 1, sem contar o mês duas vezes.
  O valor pago entra na perda como desembolso efetivo, corrigido como as custas da cliente.
- Extinção parcial: os honorários usam a "Proporção Honorários (%)" como parcela do valor da
  causa atribuível ao réu excluído. As custas da própria cliente não entram como perda, porque o
  processo continua e elas ainda podem ser recuperadas do réu que permanece.

## Motivo

Isolar a mudança. Os modos 1 a 3 não são tocados, e a suíte de testes existente funciona como
prova disso. O módulo novo é pequeno e pode ser lido e auditado sozinho.
