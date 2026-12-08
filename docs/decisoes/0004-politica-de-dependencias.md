# 0004 — Política de dependências: versão mais recente ou justificativa com prazo

- **Situação:** aceita e implementada; pendências ao fim do registro
- **Data:** 2026-12-07

## Contexto

O Nash System depende de cerca de 90 pacotes de terceiros, contando as dependências
indiretas. Ataques à cadeia de suprimentos (pacote comprometido no PyPI, versão maliciosa
publicada com o nome de um pacote legítimo, arquivo alterado no ambiente) passaram a ser
comuns. A CI já rodava o `pip-audit`, mas faltavam três coisas: saber por que cada pacote está
numa versão antiga, conferir se os arquivos instalados são os originais e enxergar pacotes
declarados que o código não usa.

Na primeira auditoria (2026-12-07) apareceram:

- 30 vulnerabilidades no `filelock` 4.2.4, corrigidas na 4.3.0. O código não importa o
  `filelock`.
- `google-generativeai`, SDK que o Google descontinuou (status "Inactive" no PyPI), ainda no
  requirements. O `leitor_processos.py` já importa o SDK novo (`google-genai`), que não está no
  requirements nem instalado: o leitor de processos não roda no ambiente atual. O SDK antigo
  prende `protobuf` < 6, `grpcio-status` 1.71 e `google-ai-generativelanguage` 0.6.15.
- 12 pacotes declarados sem uso no código (`weasyprint`, `pypdf`, `xlrd`, `odfpy`,
  `websockets` e outros).
- `pyasn1` e `pyasn1_modules` sem versão fixada.
- 45 pacotes atrás da versão mais recente, sem nenhum motivo registrado.

## Decisão

1. Todo pacote fica na versão mais recente do PyPI. Se não ficar, recebe uma entrada em
   `docs/dependencias.toml` com versão, categoria (incompatibilidade, bug,
   bloqueado-por-dependencia ou aguardando-teste), motivo e data de revisão.
2. A justificativa vale só para a versão em que foi escrita e só até a data de revisão.
   Depois disso, o pacote volta a ser pendência.
3. Justificativa não silencia vulnerabilidade: CVE conhecida é sempre achado crítico.
4. Toda linha do `requirements.txt` usa `==`.
5. O `auditoria_dependencias.py` confere tudo isso e termina com código 1 quando há crítico
   ou pendência, para poder bloquear a CI.

## Motivo

- Uma versão antiga sem motivo registrado não deixa ver se o atraso foi decisão ou
  esquecimento. Com o motivo e o prazo escritos, um revisor externo entende o atraso sem
  perguntar a ninguém.
- O prazo evita que uma justificativa antiga continue valendo depois que o problema foi
  resolvido no pacote.
- Cada pacote sem uso é código de terceiro executado (às vezes na instalação) sem trazer
  nenhum benefício. Removê-lo reduz a superfície de ataque.

## Executado em 2026-12-07

- `requirements.txt` refeito a partir só do que o código usa, num ambiente limpo: de 92 para
  67 pacotes (mais 3 só para Windows, com marcador de plataforma). Saíram `filelock` 4.2.4
  (vulnerável; voltou na 4.3.3 como dependência do pip-audit), `google-generativeai` e tudo o
  que ele prendia, `weasyprint`, `pypdf`, `xlrd`, `odfpy` e outros sem uso. Entrou
  `google-genai`. Todos os pacotes foram para a versão mais recente, exceto `tenacity`
  (justificado). Suíte de testes: 90 testes passando.
- CI: actions fixadas por SHA nas versões mais recentes (checkout v7.0.1, setup-python
  v7.1.0, action-gh-release v3.0.5; a mudança incompatível dessas versões é só o runtime
  Node 24, já suportado pelos runners do GitHub), `pip` fixado, `pyinstaller` e `pip-audit`
  vindos do requirements, Python 3.15 igual ao local, permissão de escrita só no job, token
  não persistido no checkout e `auditoria_dependencias.py --offline` antes do build.

## Pendente

- **Pandas 4:** com o pandas 3.1, o `nash.py` emite `Pandas4Warning` em 21 linhas (entre 948 e
  1045), porque usa `.at` para criar colunas novas. Hoje o resultado é o mesmo; no pandas 4
  isso vira `KeyError`. Trocar por `.loc` antes de atualizar para o pandas 4, conferindo com a
  suíte de testes.
- Instalar com hashes (`pip-compile --generate-hashes` e `pip install --require-hashes`) para
  garantir que o pacote baixado é o publicado. A auditoria de integridade só detecta alteração
  depois da instalação.
- Rodar a auditoria completa (com versões) periodicamente, por exemplo num workflow semanal
  agendado na CI.
- Rodar a suíte de testes na CI antes do build.
