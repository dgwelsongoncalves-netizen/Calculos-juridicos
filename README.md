Markdown

# 🏛️ Nash System (v4.1)
**Assistente de Cálculos Judiciais, Liquidação de Sentença e Análise Estratégica**

O **Nash System** é uma ferramenta open-source desenvolvida em Python para automatizar o processamento de cálculos judiciais complexos, elaboração de laudos de liquidação de sentença e relatórios de proveito econômico (êxito). O sistema integra uma interface gráfica intuitiva para entrada de dados com um robusto motor matemático (desacoplado em background) que aplica rigorosamente as tabelas oficiais e a legislação processual civil vigente. 

🛡️ **Privacy by Design & LGPD:** Toda a manipulação de dados de processos e valores é executada e armazenada **localmente** (offline) na máquina do usuário. Nenhuma informação sensível é enviada para nuvens ou servidores externos, garantindo conformidade absoluta com a Lei Geral de Proteção de Dados (LGPD).

---

## 🚀 Principais Funcionalidades (Atualização v4.1)

- **Adequação ao Art. 523, § 2º CPC (Novo):** Cálculo inteligente de pagamento voluntário parcial. O sistema deduz matematicamente o depósito feito no prazo de 15 dias e faz incidir a multa (10%) e honorários (10%) **exclusivamente** sobre o saldo devedor remanescente.
- **Dashboard Estratégico (Viabilidade Financeira):** Renderização gráfica em tempo real alertando sobre o risco econômico da ação. Cruza o volume de custas adiantadas (*Sunk Cost*) com o pedido principal e o status de Justiça Gratuita da parte adversa para apontar inviabilidade econômica.
- **Módulo de Quebra de Acordos:** Aba dedicada para calcular inadimplementos de acordos homologados, permitindo imputar parcelas pagas, multas contratuais moratórias, honorários de retomada e a reversão de descontos confessados.
- **Conta Gráfica Dinâmica (Amortização Art. 354 do CC):** Abatimento automático de múltiplos depósitos judiciais, bloqueios (Sisbajud) ou expedições de alvarás diretamente na linha do tempo do cálculo, expurgando juros excessivos.
- **Arquitetura Desacoplada (MVC):** Interface gráfica (`interface_v3.py`) operando independentemente do motor matemático (`nash.py`), com carregamento preguiçoso (*lazy loading*) de bibliotecas pesadas para inicialização instantânea da GUI.

---

## 📖 Dicionário de Regras Matemáticas

Na aba **Danos** ou **Quebra de Acordo**, selecione o critério correspondente determinado no título judicial:

*   **`R1`**: TJMG + Juros de 1% a.m. (Padrão clássico).
*   **`R2`**: Taxa Selic (critério único de correção e juros).
*   **`R3`**: TJMG + Juros de 1% a.m. até 08/2024; após, transição para Taxa Selic.
*   **`R4`**: TJMG + Juros de 1% a.m. até 08/2024; após, transição para a **Lei 14.905/24** (IPCA + Taxa Legal).
*   **`R5`**: Taxa Selic até 08/2024; após, transição para a **Lei 14.905/24** (Tema 1.368 do STJ).
*   **`R6`**: Aplicação integral da **Lei 14.905/24** (IPCA + Taxa Legal) desde a origem.
*   **`R7`**: TJMG (Correção Monetária) + Taxa Legal Retroativa (Juros de Mora).
*   *Fazenda Pública:* O sistema aplica automaticamente o Regime da EC 113 / Tema 810 do STF se a flag correspondente for ativada nos parâmetros iniciais.

---

## 📋 Passo a Passo de Uso (Nova Interface)

### Gerando um Laudo
1. **Aba "Parâmetros Gerais":** Preencha os dados básicos. Defina o *Termo Inicial dos Juros*, Justiça Gratuita (Adversa) e os Honorários. 
    * *Nota:* Caso tenha havido depósito parcial em cumprimento de sentença, altere a opção "Pagamento Voluntário 15d" para **Parcial** e informe o valor no campo correspondente para aplicação escorreita do Art. 523, §2º.
2. **Aba "Danos Principais":** Cadastre os valores históricos. Em atuações pela defesa (RÉU), informe o *Valor Pedido Inicial* para que o sistema emita o **Relatório de Êxito** (economia gerada ao cliente).
3. **Aba "Visão Estratégica":** Acompanhe o gráfico de risco financeiro gerado automaticamente com base nos valores informados.
4. **Exportação:** Clique em **"🚀 Salvar Template e Gerar Cálculo"**. O sistema salvará o banco de dados (`.xlsx`), gerará o laudo detalhado e, de forma subjacente, converterá os relatórios para PDF.

### Importação Histórica
Para atualizar um cálculo antigo, clique em **"📂 Importar Planilha Antiga"** e selecione qualquer arquivo `.xlsx` gerado pelo Nash. O sistema reconstruirá o banco de dados inteiro na tela, pronto para você adicionar novos bloqueios ou alterar regras.

---

## ⚖️ Modo 4 — Sucumbência do Cliente (v4.7.0)

Para quando a cliente está no **polo ativo** e perde: improcedência (art. 487, I, CPC) ou extinção sem resolução de mérito (art. 485, CPC), total ou só em relação a um dos réus. O modo não se aplica ao polo passivo.

**Como preencher:**
1. Em "PASSO 1", escolha **4. Sucumbência do Cliente**. A atuação fica travada em AUTOR, e o art. 523 e os juros de custas do modo 1 ficam desligados.
2. Preencha:
   - Valor da Causa e Data da Propositura (ou Honorários Fixos e Data da Sentença);
   - percentual de honorários e, se houver, a majoração recursal (o teto de 20% é verificado);
   - Desfecho e Regra de Atualização;
   - termo dos juros dos honorários (trânsito em julgado ou intimação para pagamento) e a data correspondente;
   - se a cliente tem justiça gratuita.
3. **Aba 3 (Custas):** lance as custas pagas pela cliente. Custas que a parte adversa adiantou e a cliente deve reembolsar levam `[ADVERSA]` na descrição.
4. **Aba 2 (opcional):** os pedidos não acolhidos. Entram no laudo só como informação, fora do total.
5. **Extinção parcial:** use "Proporção Honorários (%)" para a parcela do valor da causa atribuível ao réu excluído.

**Resultado:** o laudo "Demonstrativo de Sucumbência do Cliente" separa:
- (a) as custas pagas pela cliente;
- (b) o devido à parte adversa (honorários + custas `[ADVERSA]`), com a exigibilidade suspensa por 5 anos se a cliente tiver justiça gratuita (art. 98, §3º, CPC);
- (c) a pretensão não acolhida, informativa.

Se a data do termo dos juros ainda não ocorreu, o cálculo sai só com correção, e o laudo diz isso. Esse cenário serve para avaliar se vale recorrer.

**Cumprimento de sentença contra a cliente (v4.7.1):** se a parte adversa cobrar e a cliente não pagar em 15 dias, marque "Pagou em 15 dias" = Não (multa e honorários de 10%, art. 523, §1º, CPC) ou Parcial (informe valor e data; o pagamento é abatido na data, juros primeiro). "Cobrar Juros sobre Custas" vale, no modo 4, para as custas `[ADVERSA]`, pelo termo dos honorários.

**Limitações conhecidas do modo 4:**
- A majoração recursal só é aceita em percentual. Com honorários fixos, informe o valor já majorado.
- Contra a Fazenda Pública, o teto verificado é o geral de 20%. As faixas do art. 85, §3º, CPC não são aplicadas automaticamente.
- Nas regras com Selic (R2, R3 e R5), o fator muda de natureza quando os juros começam, porque a Selic engloba correção e juros (ver `docs/decisoes/0001`).

## 📊 Painel Gerencial e Pasta de Rede (v4.6.4)

Cada cálculo concluído gera um registro (JSON) com os totais: créditos, custas a recuperar, custas irrecuperáveis por justiça gratuita, honorários e êxito. O painel "Dashboard (Admin)" consolida os registros de todas as máquinas.

**Configuração (uma vez por máquina):** clique em **🗂️ Pasta de Rede** no topo da janela e escolha a pasta compartilhada do escritório. A escolha fica em `~/.nash/config.json`. Também é possível definir a variável de ambiente `NASH_PASTA_ANALYTICS`, que tem prioridade sobre o arquivo.

**Funcionamento:** o registro é gravado em `~/.nash_analytics` (cópia local) e copiado para `<pasta de rede>/<usuário>/`. Se a rede estiver fora do ar, a cópia é feita na próxima abertura do programa. Um registro apagado pelo administrador na rede não é reenviado.

**Dados tratados (LGPD):** número do processo, usuário da máquina, tipo de ação, base e percentual de honorários e valores agregados. No modo 4, também o desfecho (improcedência ou extinção) e os valores agregados da perda (exigível, suspensa e pretensão não acolhida). Nomes de cliente e de parte adversa **não** são gravados; registros antigos que os continham são regravados sem esses campos ao serem enviados à rede. A finalidade é a gestão financeira interna do escritório. **Prazo de retenção: a definir** (pendente).

## 💻 Instruções para Desenvolvedores e Equipe Técnica

### Instalação de Dependências
Python 3.15 (o mesmo da CI).

```bash
python3.15 -m venv venv
venv/bin/pip install -r requirements.txt

(Dependências principais: pandas, openpyxl, python-bcb, pytest para a suíte de testes)
Execução em Ambiente de Desenvolvimento

Para operar a interface nativamente via Python (necessário ter o LibreOffice instalado nas variáveis de ambiente para conversão invisível de PDF):
Bash

python interface_v3.py

Execução via Linha de Comando (Modo Backend / Headless)

Para chamadas de automação corporativa, o motor pode ser acionado silenciosamente:
Bash

python nash.py "caminho/do/template.xlsx" "caminho/do/laudo_final.xlsx"

Rotina de Compilação (CI/CD Windows)

O projeto conta com workflows no GitHub Actions que utilizam o Inno Setup para empacotar a aplicação em um instalador Windows robusto. Caso deseje compilar manualmente via PyInstaller (para binário único):
Bash

pyinstaller --noconfirm --windowed --onefile --name "nash" --icon=dr_nash.ico --add-data "dr_nash.ico;." interface_v3.py

### Atualização mensal da tabela do TJMG

O TJMG disponibiliza a tabela de fatores de atualização monetária a partir da segunda quinzena de cada mês. Depois de baixar a planilha (.xlsx) no portal do TJMG:

```bash
venv/bin/python atualizar_tabela_tjmg.py ~/Downloads/<planilha baixada>.xlsx
```

O script mostra o resumo (validade, mês acrescentado, conferência dos fatores) e pede confirmação. Depois grava a tabela, faz um commit só com ela e envia ao GitHub. Não é preciso editar código nem fazer commit à mão. Opções: `--sim` (sem confirmação) e `--sem-envio` (só o commit).

O script recusa a planilha, sem alterar nada, quando:
- o formato mudou (aba `Plan1`, cabeçalho `ANO | MÊS | ÍNDICE` na linha 9, que é onde o motor lê);
- falta algum mês, ou a validade não corresponde ao último mês;
- a tabela não é mais nova que a publicada;
- algum fator histórico não bate com a regra do TJMG: a cada mês, todos os fatores antigos são multiplicados pelo fator do mês acrescentado e arredondados para 7 casas. Ver `tabela_tjmg.py` e a decisão 0005.

As máquinas com o Nash instalado baixam a tabela nova sozinhas. Enquanto a cópia local não valer para o mês corrente, consultam o GitHub no máximo a cada 6 horas. Só aceitam o arquivo se o SHA-256 bater com `tabela_tjmg.xlsx.sha256` e se ele passar na mesma validação contra a cópia local. O envio da tabela não gera instalador novo. Cada publicação fica registrada em `Tabelas_Oficiais/historico_tjmg.csv` e em `logs/atualizar_tabela_tjmg.log`.

### Auditoria das bibliotecas de terceiros (cadeia de suprimentos)

O script `auditoria_dependencias.py` confere as bibliotecas instaladas no `venv`:

1. **Fixação:** toda linha do `requirements.txt` usa `==` e o ambiente tem exatamente essa versão.
2. **Integridade:** o SHA-256 de cada arquivo instalado bate com o registrado na instalação (arquivo `RECORD` do pacote).
3. **Uso real:** aponta import sem pacote instalado e pacote declarado que ninguém usa.
4. **Vulnerabilidades:** roda o `pip-audit` (base PyPA/OSV).
5. **Versões:** todo pacote fora da versão mais recente precisa de justificativa em `docs/dependencias.toml` (categoria, motivo, versão e data de revisão). Justificativa vencida ou escrita para outra versão volta a ser pendência.

```bash
venv/bin/python auditoria_dependencias.py            # completa (consulta PyPI e OSV)
venv/bin/python auditoria_dependencias.py --offline  # só as verificações 1 a 3
venv/bin/python -m pytest test_auditoria_dependencias.py
```

As etapas 4 e 5 enviam ao PyPI e à base OSV apenas nomes e versões de pacotes públicos. Saída: código 0 (sem pendências), 1 (crítico ou pendência), 2 (erro). O log fica em `logs/auditoria_dependencias.log` (rotação: 5 arquivos de 1 MB) e o relatório JSON em `Relatorios_Auditoria/`, com versão do script, commit e hashes do `requirements.txt` e do `docs/dependencias.toml`. Não há dados pessoais nesses arquivos.

**Limitações:** a verificação de integridade detecta arquivo alterado *depois* da instalação, mas não um pacote que já veio malicioso do PyPI (o `RECORD` vem dentro do próprio pacote). Para isso é preciso instalar com hashes conferidos (`pip install --require-hashes`), o que ainda não está adotado. Ver `docs/decisoes/0004-politica-de-dependencias.md`.

📂 Estrutura do Repositório (v4.1)
Plaintext

├── Tabelas_Oficiais/
│   ├── tabela_tjmg.xlsx         # Matriz oficial do TJMG (Atualizar mensalmente)
│   ├── tabela_tjmg.xlsx.sha256  # Hash da tabela publicada (conferido pelo programa)
│   ├── historico_tjmg.csv       # Histórico das publicações da tabela
│   └── cache_bcb.csv            # Cache dinâmico (Fallback) da API do Banco Central
├── interface_v3.py              # Interface Gráfica de Usuário (Tkinter) e gestão de abas
├── nash.py                      # Motor Matemático Central (Lógica contábil e jurídica)
├── sucumbencia.py               # Modo 4: sucumbência do cliente (cálculo e laudo)
├── opcoes_sucumbencia.py        # Nomes de campos do modo 4, compartilhados com a interface
├── analytics_nash.py            # Registro e consolidação dos indicadores do escritório
├── test_nash.py                 # Suíte de testes unitários (pytest)
├── test_sucumbencia.py          # Testes do modo 4 (casos de referência com índices sintéticos)
├── test_analytics_nash.py       # Testes do registro gerencial
├── docs/decisoes/               # Registros de decisões de arquitetura
├── docs/dependencias.toml       # Justificativas de versões mantidas (auditoria de dependências)
├── auditoria_dependencias.py    # Auditoria das bibliotecas de terceiros
├── atualizar_tabela_tjmg.py     # Publica a tabela mensal do TJMG (valida, commit e envio)
├── tabela_tjmg.py               # Leitura e validação da tabela do TJMG
├── CHANGELOG.md                 # Mudanças por versão
├── dr_nash.ico                  # Ícone nativo da aplicação para executáveis
├── requirements.txt             # Dependências fixadas de ecossistema
└── README.md                    # Documentação Oficial

📄 Licença

Distribuído sob a licença GNU General Public License v3.0 (GPLv3). Veja LICENSE para mais informações. Fomentamos o compartilhamento de código limpo e o livre aprimoramento de ferramentas jurídicas.