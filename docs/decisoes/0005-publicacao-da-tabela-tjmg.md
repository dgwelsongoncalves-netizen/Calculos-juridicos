# 0005 — Publicação da tabela do TJMG por script, com validação e hash

- **Situação:** aceita e implementada na v4.7.2
- **Data:** 2026-12-07

## Contexto

O motor corrige valores pela tabela de fatores de atualização monetária da Contadoria
Judicial do TJMG. A tabela é publicada todo mês, a partir da segunda quinzena. O fluxo
manual era: baixar a planilha, trocar `Tabelas_Oficiais/tabela_tjmg.xlsx`, fazer o commit e
enviar. As máquinas com o Nash instalado baixavam o arquivo do GitHub.

Problemas desse fluxo:

- **Nenhuma conferência do conteúdo.** O programa aceitava qualquer arquivo com mais de
  5 KB. Uma planilha errada, corrompida ou adulterada iria direto para os cálculos de todas
  as máquinas.
- **Atraso de até um mês.** O programa decidia baixar pela data do arquivo local. Se
  consultasse no início do mês, antes da publicação, só voltava a consultar no mês seguinte.
- **Instalador a cada tabela.** Cada push da tabela gerava um instalador novo e
  sobrescrevia a release da versão.
- **Passos manuais repetitivos.**

O TJMG publica a tabela em PDF, num endereço que muda a cada mês. Baixá-la direto do portal
seria frágil. A planilha .xlsx continua sendo baixada à mão.

## Decisão

1. `atualizar_tabela_tjmg.py` faz a publicação: valida, grava, faz o commit só dos arquivos
   da tabela e envia (`git push`, nunca `--force`).
2. A validação (`tabela_tjmg.py`) usa uma regra observada nas versões de jul. a nov./2026:
   a cada mês, o TJMG acrescenta o mês novo e multiplica todos os fatores antigos pelo fator
   desse mês (K), arredondando para 7 casas. Cada fator histórico precisa satisfazer
   `|novo − antigo × K| ≤ (n + 1)·5×10⁻⁸ + antigo·n·5×10⁻⁸`, com n = meses acrescentados.
   Foi conferido em todas as 10 combinações de versões do histórico, inclusive pulando até
   4 meses. Uma alteração de 0,0001% em um fator é recusada. Uma de 0,00001% passa, o que
   equivale a R$ 0,10 em R$ 1 milhão.
3. O hash SHA-256 da tabela publicada vai para `tabela_tjmg.xlsx.sha256`. O programa só
   aceita o download se o hash bater e se a tabela passar na mesma validação contra a cópia
   local. Senão, mantém a cópia local e registra o motivo no log.
4. O programa decide consultar pela validade escrita na tabela, no máximo a cada 6 horas.
5. Push que altere só `Tabelas_Oficiais/` não roda o build (`paths-ignore`).

## Motivo

- A regra do TJMG confere todos os ~745 fatores sem depender de outra fonte. Uma tabela
  digitada errado, truncada ou adulterada é recusada antes de chegar a um laudo.
- O hash detecta download incompleto ou trocado no caminho.
- A validação no programa também protege contra uma publicação indevida no repositório:
  quem alterasse fatores históricos no GitHub teria a tabela recusada nas máquinas.
- O commit restrito aos arquivos da tabela não leva junto mudanças em andamento (ex.:
  `cache_bcb.csv`).

## Limitações

- A regra vale enquanto o TJMG mantiver esse método. Se ele mudar (por exemplo, por uma
  revisão retroativa do índice), a planilha será recusada. Aí é preciso conferir a mudança
  com a publicação oficial e ajustar `tabela_tjmg.py`, com registro em nova decisão.
- O mês novo não tem como ser conferido pela regra, porque ele é o próprio K. Uma conferência
  independente seria compará-lo ao índice oficial (por exemplo, INPC/ICGJ via `python-bcb`).
  Fica como melhoria futura.
- O hash e a tabela vêm do mesmo repositório. O hash não protege contra quem controle o
  repositório; quem protege é a validação dos fatores históricos (item 3).
