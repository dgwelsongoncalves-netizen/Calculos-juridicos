# Changelog

## [4.6.5] - 2026-12-03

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
