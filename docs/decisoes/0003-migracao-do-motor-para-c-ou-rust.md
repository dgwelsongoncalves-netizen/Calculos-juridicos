# 0003 — Migração do motor para C ou Rust

- **Situação:** adiada. Reavaliar quando os critérios abaixo forem atendidos.
- **Data:** 2026-12-04
- **Preferência registrada:** C (preferível) ou Rust (aceitável)

## Contexto

Surgiu a ideia de manter o motor matemático do Nash em uma linguagem de nível mais baixo. Este
registro separa as vantagens reais das que não se aplicam ao Nash, para que a decisão possa ser
retomada no futuro sem refazer a análise.

## O que não seria vantagem

- **Velocidade.** Um laudo envolve dezenas de multiplicações. O tempo de execução está em outras
  etapas: abrir o Excel com pandas, consultar a API do BCB e converter para PDF com o
  LibreOffice. Nenhuma delas fica mais rápida com o cálculo em C ou Rust.
- **Segurança de memória.** O Python já não tem falhas de memória. O Rust protege contra um
  problema que o Nash não tem hoje, e o C introduziria esse problema.
- **Correção jurídica.** Os defeitos das versões 4.6.4 a 4.6.7 foram regras aplicadas de forma
  errada (Selic usada como correção pura, pagamento parcial pelo valor nominal, bloqueios
  ignorados). Esses erros passariam iguais para qualquer linguagem.
- **Tamanho do instalador.** O executável é grande por causa do pandas e do openpyxl, que
  continuariam necessários na interface e na leitura das planilhas.

## O que seria vantagem real

1. **Uma segunda implementação independente, para conferir a primeira.** É a maior vantagem. O
   `oraculo_nash.py` já reimplementa parte das regras em Python para conferir o motor, mas usa
   a mesma linguagem e as mesmas bibliotecas (pandas). Um núcleo em C ou Rust, escrito a partir
   das fontes normativas e não do código Python, e comparado com o motor em milhares de
   cenários, pegaria erros que um oráculo na mesma linguagem tende a repetir.
2. **Tipos que impedem erros de regra (Rust).** Um `enum Regra { R1, …, R7 }` obriga o
   compilador a exigir o tratamento de todas as regras. Hoje, na quebra de acordo, uma regra
   não reconhecida no campo "Regra de Atualização Pós-Quebra" é calculada em silêncio pela R1
   (`get_fator_acordo`, ramo `else`). Tipos distintos para "reais",
   "fator" e "taxa" impediriam somar um fator a um valor. Observação: parte disso pode ser obtida
   no próprio Python com `enum.Enum` e verificação de tipos (mypy), a um custo muito menor.
3. **Longevidade e alcance (C).** Código C de décadas atrás ainda compila. Uma biblioteca C pode
   ser chamada de praticamente qualquer ambiente (Python via `ctypes`/`cffi`, LibreOffice,
   Excel, um serviço web) sem levar o Python junto.
4. **Volume futuro.** Se um dia o escritório quiser recalcular toda a carteira de uma vez ou
   simular cenários de risco em massa (milhares de combinações de datas e regras), aí a
   velocidade passa a contar.

## C ou Rust, para o Nash

| Critério | C | Rust |
|---|---|---|
| Aritmética decimal | Não há tipo decimal portátil. Os tipos decimais do C23 (`_Decimal64`/`_Decimal128`) não existem no compilador da Microsoft. Solução: `libmpdec`, a mesma biblioteca que implementa o `decimal` do Python, o que dá resultados idênticos aos do Python | Crate `rust_decimal` (28 dígitos significativos) |
| Datas | Aritmética de meses manual | Crates `chrono` / `time` |
| Chamada a partir do Python | `ctypes` ou `cffi`, sem ferramenta extra | `PyO3` + `maturin` |
| Compilação no CI do Windows | MSVC ou MinGW | `cargo` (instalação simples) |
| Riscos | Comportamento indefinido, gestão manual de memória | Curva de aprendizado; compilação mais lenta |
| Revisão por terceiros | Muito difundido | Menos difundido |

**Como o C ficaria seguro o bastante:** se for C, o núcleo deve ser estreito. Ele recebe do
Python vetores de taxas mensais e datas já convertidas em índices de mês (inteiros), devolve
fatores e não lê arquivos, não manipula texto e não aloca estruturas dinâmicas. Com
`libmpdec`, o C e o Python usam exatamente a mesma aritmética decimal. A leitura das planilhas,
que é onde estão os riscos de memória num programa em C, continuaria em Python.

## Decisão

Adiar a migração. A ordem recomendada é:

1. Executar a decisão 0002 (`Decimal` e divisão do `nash.py`). Sem um motor isolado em funções
   puras, não há o que migrar.
2. Introduzir `enum` e verificação de tipos no Python, para obter boa parte da vantagem 2 sem
   trocar de linguagem.
3. Reavaliar este registro se ocorrer pelo menos uma destas situações:
   - houver interesse numa segunda implementação independente para conferência (vantagem 1);
   - o motor precisar ser usado fora do Python (vantagem 3);
   - surgir demanda de cálculo em massa (vantagem 4).
4. Se a migração for aprovada, começar pelo núcleo numérico em C com `libmpdec`, chamado por
   `ctypes`. Os dois motores rodariam em paralelo, comparados pelo oráculo, até que os resultados
   coincidam em todos os cenários.

## Motivo

O custo (reescrever, validar de novo, manter duas linguagens e um compilador no CI) é alto
agora, e o ganho principal, a precisão, vem do `Decimal` do Python, que já é implementado em C
(`libmpdec`). A vantagem que só a outra linguagem dá, a implementação independente, fica mais
barata e mais confiável depois que o motor estiver modularizado.
