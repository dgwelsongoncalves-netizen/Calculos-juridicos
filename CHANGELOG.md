# Changelog

## [4.6.7] - 2026-12-03

### Corrigido
- **Pagamento parcial do art. 523, §2º, CPC:** o valor pago era subtraído pelo valor nominal, sem atualização, do total atualizado até hoje. Isso aumentava a base da multa e dos honorários. Se o depósito também estivesse na Aba 4, era descontado duas vezes. Agora o pagamento é abatido na sua data (juros primeiro, art. 354 CC), e a multa e os honorários de 10% incidem sobre o saldo restante atualizado até hoje (correção + juros), conforme o critério do escritório. Isso equivale a apurar a diferença na data do depósito e atualizá-la até hoje.
- **Quebra de acordo:** "Parcial" era tratado como "Não" (multa sobre o total). Agora segue o mesmo critério.
- **Painel:** no cálculo com bloqueios, os honorários do art. 523 eram contados como crédito do cliente, e não como honorários.

### Alterado
- Novo campo **"Data do Pagamento Parcial (523)"**, obrigatório quando o pagamento foi "Parcial". O valor e a data só ficam editáveis com "Parcial" selecionado.
- Sem pagamento parcial, o total dos laudos é idêntico ao da v4.6.6 (168 cenários comparados).

 - 2026-12-03

### Corrigido
- **Quebra de acordo com bloqueios/depósitos:** os valores lançados na Aba 4 eram ignorados nas modalidades 1 e 2 e não apareciam no laudo (defeito antigo, anterior à v4.6.4). Agora a dívida (saldo + multa e honorários contratuais + custas + art. 523) é consolidada na data do 1º bloqueio. Cada bloqueio é imputado primeiro nos juros e depois no capital (art. 354 do CC), e o saldo restante é atualizado pela regra do acordo até hoje. Custas e parcelas posteriores ao 1º bloqueio entram na data em que ocorreram. Bloqueio maior que a dívida aparece como excesso a restituir. Bloqueio anterior à data do inadimplemento gera erro: deve ser lançado como parcela paga.
- Sem bloqueios, o resultado é idêntico ao da v4.6.5 (84 cenários comparados).
- O resumo rápido da tela, no modo quebra de acordo, passou a descontar os bloqueios.

 - 2026-12-03

### Corrigido
- **Pasta de rede:** o endereço `smb://...` copiado do gerenciador de arquivos era salvo como caminho e a pasta ficava inacessível, mas a tela dizia "configurada". Agora o endereço é convertido (`\\servidor\pasta` no Windows; montagem GVFS no Linux), e a gravação é testada antes de salvar. Configurações antigas com `smb:` são corrigidas ao abrir o programa.
- O aviso no topo da janela distingue "Rede conectada" de "Pasta de rede inacessível".

## [4.6.4] - 2026-12-03

### Corrigido
- **Honorários sobre o valor da causa** passam a usar só correção monetária, sem juros (art. 85, §2º, CPC). Antes, nas regras R3 e R5 o fator incluía a Selic, que embute juros. Nova função `fator_correcao_monetaria_pura`.
- **Valor da causa sem "Data Propositura"** (ou sem valor): o motor passava em silêncio para "% sobre a condenação" (com juros), e o laudo continuava indicando "Valor da Causa". Agora exibe um erro explicando o campo que falta.
- **R5 (Selic até 08/24; após, Lei 14.905)**: quando os juros começavam depois de 08/2024, o IPCA entre 09/2024 e o início dos juros era contado duas vezes.
- **Termo inicial dos juros sem a data correspondente** (Citação, Evento, Propositura ou Trânsito em branco): o cálculo saía sem juros, sem aviso. Agora exibe um erro.
- **Relatório de viabilidade**: a coluna "Valor Atualizado (Hoje)" saía zerada porque o relatório era gerado antes da atualização.
- **Percentuais**: "1%" era lido como 100%, e um valor ilegível virava 100% sem aviso.
- **Registros do painel**: um cálculo gerava dois registros (estimado e real); cálculos cancelados ou com erro e o "Só Salvar Template" também geravam registro; custas marcadas com [SUNK] eram descontadas duas vezes; a tela era lida fora da thread principal.

### Alterado
- O envio semanal de ZIP pelo Telegram foi substituído pela **pasta de rede compartilhada** (`analytics_nash.py`). O envio não funcionava nas máquinas instaladas porque o `.env` com o token não vai no instalador.
- Os registros não guardam mais nomes de cliente nem de parte adversa (minimização, LGPD). No painel, a coluna "Cliente" virou "Tipo de Ação".
- O laudo indica "Valor da Causa (só correção, sem juros)" como base dos honorários.
