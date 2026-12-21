# Changelog

## [Não lançado]

### Corrigido
- **Aba "7. Dashboard (Admin)" ausente na máquina nova:** a aba só aparece para os usuários do sistema listados no código, e o nome de usuário mudou na migração. Usuário novo incluído na lista, agora em `USUARIOS_DASHBOARD_ADMIN` (`interface_v3.py`).

## [4.7.5] - 2026-12-20

### Corrigido
- **Correção pela tabela do TJMG sem o último mês:** a tabela "válida para novembro" termina em outubro, e o fator do mês de validade é 1,0. Quando o cálculo ia até o mês de validade ou depois, o motor dividia pelo último fator da tabela (outubro) e anulava o INPC desse mês. Com a tabela de novembro/2026, a correção saía 0,22% menor. Afetava os cálculos atualizados até a data atual pela tabela do TJMG: R1 em todos os modos, inclusive custas no modo 3. Trechos que terminam num mês que está na tabela (ex.: até 08/2024 em R3, R4 e R7) não mudam.
- Tabela um mês atrasada em relação ao cálculo (normal até a publicação, na segunda quinzena): a correção vai até o mês de validade, e o log agora registra o mês que falta. Com dois meses de atraso, o cálculo continua recusado.
- Mês inicial ausente da tabela gera erro, em vez de usar o último fator.

## [4.7.4] - 2026-12-16

### Corrigido
- **"Erro BCB: Only valid with DatetimeIndex... but got an instance of 'MultiIndex'" em qualquer cálculo, inclusive só com R1:** desde a auditoria de dependências (python-bcb 0.4.0 → 0.5.0), a série da poupança (SGS 195), que tem data final, passou a vir com índice duplo (`Date`, `enddate`). O `resample` falhava, toda a consulta à API era descartada e o cálculo caía no cache local. Quando o cache não cobria o período (ex.: começava em 10/2018 e o cálculo precisava de 2017), a conferência da v4.7.3 recusava o cálculo. Como as taxas do BCB são carregadas em todo cálculo, independentemente da regra, até cálculos só com R1 eram barrados.
- A série é normalizada para o índice da data inicial nos dois formatos (0.4.0 e 0.5.0). A coluna `dataFim` deixa de ir para o cache.
- Teste de regressão em `test_nash.py` com os dois formatos, usando dados sintéticos e sem acesso à rede.
- **"Erro BCB: Download error: code = 433":** em 16/12/2026 a API do BCB passou a responder HTTP 304 sem dados para uma URL exata (IPCA de 01/01/2017 a 16/12/2026), enquanto o mesmo período com outra data final respondia 200. É uma resposta espúria do servidor ou da CDN do BCB. Uma única série falhando descartava a consulta inteira, e o cálculo caía no cache. Agora cada série que falha é consultada de novo com outra data final (fim do mês e, depois, fim do ano). Os dados são os mesmos, porque o SGS só devolve o que já foi publicado. Cada tentativa fica registrada no log. Testes de regressão em `test_nash.py`.
- **Cálculo que não usa taxa do BCB não depende mais do BCB:** antes, todo cálculo consultava o Banco Central logo no início e era recusado se a API e o cache falhassem, mesmo quando só usava R1 (tabela da CGJ/TJMG + juros de 1% a.m.). Agora as taxas são buscadas só quando alguma fórmula as lê, nos modos 1, 3 e 4 (`TaxasBCBSobDemanda`). Regras que usam Selic, IPCA, IPCA-E ou poupança continuam com a conferência de cobertura e são recusadas sem as taxas, nunca com fator 1,0. O log registra quando o cálculo terminou sem consultar o BCB. No modo 1, as custas continuam corrigidas pela Lei 14.905/24 (IPCA + taxa legal) qualquer que seja a regra dos danos. Por isso, um cálculo com custas ainda consulta o BCB. Testes em `test_nash.py` e `test_sucumbencia.py`.

## [4.7.3] - 2026-12-10

### Corrigido
- **R5 com "Fator Acumulado" 1,0000000 na fase 1 (Selic até 08/2024 não aplicada):** a cada consulta bem-sucedida à API do BCB, o cache local (`Tabelas_Oficiais/cache_bcb.csv`) era sobrescrito só com o período daquele cálculo. Depois de um cálculo com datas recentes, o cache passava a começar, por exemplo, em 10/2024. Se a API falhasse no cálculo seguinte, o motor usava esse cache e os meses ausentes entravam como fator 1,0, sem aviso: a Selic da fase 1 não era aplicada e o IPCA da fase 2 começava em 10/2024. O mesmo afetava as demais regras que usam Selic, IPCA, IPCA-E ou poupança.
- O cache agora é mesclado: os meses já gravados são mantidos, e o dado novo prevalece no mesmo mês.
- Antes de calcular, o motor confere se Selic, IPCA, IPCA-E e poupança têm todos os meses desde a data mais antiga do cálculo, venham da API ou do cache. Se faltar algum mês, o cálculo é recusado com mensagem que indica a série e os meses ausentes, em vez de gerar um laudo errado. A defasagem normal de publicação do IPCA no fim da série continua aceita.
- Testes de regressão em `test_nash.py` (cache truncado, mês faltando no meio, defasagem de publicação e mesclagem do cache).

## [4.7.2] - 2026-12-07

### Adicionado
- **Atualização mensal da tabela do TJMG em um comando:** `atualizar_tabela_tjmg.py <planilha baixada>.xlsx` valida a planilha, grava, faz o commit só da tabela e envia ao GitHub. A validação confere o formato que o motor lê, a sequência dos meses, a validade ("Tabela Válida para") e cada fator histórico pela regra do TJMG (fator novo = fator antigo × fator do mês acrescentado, dentro do arredondamento de 7 casas). Uma alteração de 0,0001% em um único fator já é recusada.
- `tabela_tjmg.py`: leitura e validação da tabela, compartilhadas pelo script e pelo motor.
- `Tabelas_Oficiais/tabela_tjmg.xlsx.sha256` e `Tabelas_Oficiais/historico_tjmg.csv`: hash da tabela publicada e histórico das publicações.
- Decisão 0005: publicação da tabela do TJMG.
- `auditoria_dependencias.py`: auditoria das bibliotecas de terceiros. Confere a fixação de versões, a integridade dos arquivos instalados (SHA-256 contra o `RECORD`), os imports sem pacote e os pacotes sem uso, as vulnerabilidades conhecidas (pip-audit) e as versões desatualizadas sem justificativa.
- `docs/dependencias.toml`: justificativas de versões mantidas, com categoria, motivo e data de revisão.
- Decisão 0004: política de dependências.

### Alterado
- **Sincronização da tabela do TJMG no programa instalado:** a tabela baixada do GitHub só substitui a cópia local se tiver o SHA-256 publicado e passar na mesma validação, comparada à cópia local. Antes bastava o arquivo ter mais de 5 KB. A gravação é atômica, ou seja, nunca fica uma tabela pela metade.
- A decisão de baixar passou a usar a validade escrita na tabela, e não a data do arquivo. Antes, se o programa consultasse no início do mês, a tabela publicada na segunda quinzena só chegava no mês seguinte. Agora ele consulta, no máximo a cada 6 horas, enquanto a cópia local não vale para o mês corrente.
- CI: um push que altere só `Tabelas_Oficiais/` não gera instalador novo.
- `requirements.txt` refeito: 67 pacotes, todos fixados com `==` e na versão mais recente, exceto `tenacity` (justificado). Pacotes só do Windows fixados com marcador de plataforma.
- Substituído o `google-generativeai` (descontinuado pelo Google) pelo `google-genai`, que o `leitor_processos.py` já usava mas não estava instalado.
- CI: actions fixadas por SHA (checkout v7.0.1, setup-python v7.1.0, action-gh-release v3.0.5), `pip` fixado, Python 3.15, permissão de escrita restrita ao job e auditoria de dependências antes do build.

### Removido
- Pacotes sem uso no código: `weasyprint`, `pypdf`, `xlrd`, `odfpy`, `websockets`, `brotli`, `zopfli`, `distro` e as dependências que só eles traziam.

### Segurança
- `filelock` 4.2.4, com 30 vulnerabilidades conhecidas, substituído pela 4.3.3.

## [4.7.1] - 2026-12-04

### Adicionado
- **Modo 4: art. 523, §1º, CPC contra a cliente.** O campo "Pagou em 15 dias" deixou de ficar travado no modo 4. Se a parte adversa iniciar o cumprimento de sentença e a cliente não pagar em 15 dias:
  - "Não": multa de 10% e honorários de 10% sobre o devido (honorários + custas `[ADVERSA]`);
  - "Parcial": mesmo critério do modo 1 (v4.6.7). A dívida é apurada na data do pagamento, o valor pago é imputado primeiro nos juros e depois no capital (art. 354 CC), o saldo é atualizado até hoje e os 10% + 10% incidem sobre ele. O valor pago entra na perda como desembolso efetivo, corrigido;
  - com justiça gratuita da cliente, os acréscimos também ficam com a exigibilidade suspensa;
  - o laudo ganhou a seção "Cumprimento de sentença" com a imputação do pagamento.
- O campo "Cobrar Juros sobre Custas" também foi liberado no modo 4. "Sim" aplica juros às custas `[ADVERSA]` pelo termo dos honorários; "Não" aplica só correção. As custas pagas pela própria cliente continuam sem juros.

### Alterado
- Os títulos dos cartões de modo ganharam uma segunda linha para o trecho entre parênteses, que antes ficava cortado.

### Corrigido
- Laudo do modo 4: sem art. 523, a numeração das seções pulava de 3 para 5. Agora é sequencial.

## [4.7.0] - 2026-12-04

### Adicionado
- **Modo 4 — Sucumbência do Cliente (polo ativo):** calcula o custo de uma derrota da cliente autora na improcedência (art. 487, I, CPC) e na extinção sem resolução de mérito (art. 485, CPC), total ou só em relação a um dos réus. O laudo "Demonstrativo de Sucumbência do Cliente" separa três blocos:
  - (a) custas pagas pela cliente, só com correção monetária;
  - (b) devido à parte adversa: honorários sobre o valor da causa corrigido desde o ajuizamento (art. 85, §2º, CPC; Súm. 14 STJ) ou fixos corrigidos desde a sentença (§8º), com majoração recursal somada ao percentual e teto de 20% (§11), e custas da parte adversa a reembolsar, marcadas com `[ADVERSA]` na Aba 3 (art. 82, §2º);
  - (c) pretensão não acolhida, atualizada, só como informação e fora do total.
- Juros sobre honorários e custas a reembolsar a partir do **trânsito em julgado** ou da **intimação para pagamento**, escolhido caso a caso. Se a data ainda não ocorreu, o cálculo sai só com correção e o laudo diz isso, o que permite avaliar se vale recorrer.
- **Justiça gratuita da cliente:** o devido à parte adversa aparece com exigibilidade suspensa por 5 anos após o trânsito (art. 98, §3º, CPC), separado da perda exigível.
- **Extinção parcial:** a "Proporção Honorários (%)" é a parcela do valor da causa atribuível ao réu excluído. As custas da cliente não entram como perda, porque o processo continua.
- **Painel gerencial:** cartão e coluna "Perda (Sucumbência)", com os valores suspensos entre parênteses. Neste modo, créditos, custas a recuperar e honorários a receber são gravados como zero, para não inflar os recebíveis. Registros antigos continuam funcionando (campos ausentes valem zero).
- O laudo do modo 4 traz versão, data, identificador da execução e o SHA-256 da planilha de entrada. O hash do laudo gerado vai para o log.
- Registros de decisão em `docs/decisoes/`: módulo separado para a sucumbência (0001), `Decimal` e divisão do `nash.py` (0002, a implementar) e análise de migração do motor para C ou Rust (0003, adiada).

### Alterado
- A tela grava o modo escolhido ("Modo de Cálculo") na aba Parametros do template, e ele é restaurado ao importar. Os modos 1 a 3 ignoram o campo: os resultados não mudam (suíte de testes anterior inalterada e passando).
- Novos arquivos: `sucumbencia.py` (cálculo e laudo do modo 4) e `opcoes_sucumbencia.py` (nomes de campos compartilhados com a tela, sem pandas, para não atrasar a abertura do programa). O `nash.py` só ganhou o desvio para o modo 4.

### Corrigido
- Títulos das versões 4.6.6 e 4.6.5 neste CHANGELOG, que estavam sem o número.

## [4.6.7] - 2026-12-03

### Corrigido
- **Pagamento parcial do art. 523, §2º, CPC:** o valor pago era subtraído pelo valor nominal, sem atualização, do total atualizado até hoje. Isso aumentava a base da multa e dos honorários. Se o depósito também estivesse na Aba 4, era descontado duas vezes. Agora o pagamento é abatido na sua data (juros primeiro, art. 354 CC), e a multa e os honorários de 10% incidem sobre o saldo restante atualizado até hoje (correção + juros), conforme o critério do escritório. Isso equivale a apurar a diferença na data do depósito e atualizá-la até hoje.
- **Quebra de acordo:** "Parcial" era tratado como "Não" (multa sobre o total). Agora segue o mesmo critério.
- **Painel:** no cálculo com bloqueios, os honorários do art. 523 eram contados como crédito do cliente, e não como honorários.

### Alterado
- Novo campo **"Data do Pagamento Parcial (523)"**, obrigatório quando o pagamento foi "Parcial". O valor e a data só ficam editáveis com "Parcial" selecionado.
- Sem pagamento parcial, o total dos laudos é idêntico ao da v4.6.6 (168 cenários comparados).

## [4.6.6] - 2026-12-03

### Corrigido
- **Quebra de acordo com bloqueios/depósitos:** os valores lançados na Aba 4 eram ignorados nas modalidades 1 e 2 e não apareciam no laudo (defeito antigo, anterior à v4.6.4). Agora a dívida (saldo + multa e honorários contratuais + custas + art. 523) é consolidada na data do 1º bloqueio. Cada bloqueio é imputado primeiro nos juros e depois no capital (art. 354 do CC), e o saldo restante é atualizado pela regra do acordo até hoje. Custas e parcelas posteriores ao 1º bloqueio entram na data em que ocorreram. Bloqueio maior que a dívida aparece como excesso a restituir. Bloqueio anterior à data do inadimplemento gera erro: deve ser lançado como parcela paga.
- Sem bloqueios, o resultado é idêntico ao da v4.6.5 (84 cenários comparados).
- O resumo rápido da tela, no modo quebra de acordo, passou a descontar os bloqueios.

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
