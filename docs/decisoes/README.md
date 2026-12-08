# Registro de decisões de arquitetura

Cada arquivo registra uma decisão: o contexto, o que foi decidido e o motivo. Os registros não
são apagados. Quando uma decisão muda, cria-se um novo registro que substitui o anterior, e o
antigo recebe a indicação "Substituída por NNNN".

| Nº | Decisão | Situação | Data |
|---|---|---|---|
| [0001](0001-modulo-separado-sucumbencia.md) | Sucumbência do cliente em módulo próprio (`sucumbencia.py`) | Aceita e implementada (v4.7.0) | 2026-12-04 |
| [0002](0002-decimal-e-divisao-do-nash.md) | Adotar `Decimal` nos valores monetários e dividir o `nash.py` em módulos | Aceita, a implementar | 2026-12-04 |
| [0003](0003-migracao-do-motor-para-c-ou-rust.md) | Migração do motor para C ou Rust | Adiada (critérios de reavaliação no registro) | 2026-12-04 |
| [0004](0004-politica-de-dependencias.md) | Política de dependências: versão mais recente ou justificativa com prazo | Aceita e implementada; pendências no registro | 2026-12-07 |
| [0005](0005-publicacao-da-tabela-tjmg.md) | Publicação da tabela do TJMG por script, com validação pela regra do TJMG e hash | Aceita e implementada (v4.7.2) | 2026-12-07 |
