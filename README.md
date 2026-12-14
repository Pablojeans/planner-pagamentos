# Planner de Pagamentos

[![Testes](https://github.com/Pablojeans/planner-pagamentos/actions/workflows/testes.yml/badge.svg)](https://github.com/Pablojeans/planner-pagamentos/actions/workflows/testes.yml)

Painel web para acompanhar os vencimentos de contratos e despesas recorrentes (feito para despesas de TI), ligado a uma planilha Excel. Ele mostra o que está **aguardando nota** e o que vence em **1, 3, 5, 7 ou 10 dias**, com calendário, gráfico do ano e a tabela de fornecedores mês a mês.

Feito em **Python (Flask) + SQLite**, com o painel em HTML/JS puro (sem framework e sem build). A planilha é lida com **openpyxl**.

![Painel no tema escuro](docs/painel-escuro.png)

| Tema claro | Tabela de fornecedores |
|---|---|
| ![Painel no tema claro](docs/painel-claro.png) | ![Tabela de fornecedores](docs/fornecedores.png) |

> As telas usam os **dados fictícios** do exemplo (`dados/dados_iniciais.json` e `exemplo/CONTROLE_PAGAMENTOS_EXEMPLO.xlsx`).

## Funcionalidades

- **Avisos de vencimento** por faixa: aguardando nota, hoje/1 dia, 3, 5, 7 e 10 dias.
- **Calendário** do mês com os vencimentos de cada dia (as pendências aparecem primeiro).
- **Gráfico do ano**: notas lançadas, aguardando nota e previsto a vencer.
- **Tabela de fornecedores** com os 12 meses: clique num mês para lançar a nota (número e valor).
- **Planilha Excel como fonte**: a equipe lança na planilha e o painel se atualiza sozinho ao salvar.
- **Adiantamentos** (boleto antes da nota), por fornecedor ou por mês.
- Menu lateral, topo fixo, **tema claro/escuro** e **tela cheia**.
- Avisos por **e-mail** (`avisos.py`) e uma pequena **API** JSON.
- Acesso pela rede local, com senha opcional.

## Como rodar

**Windows:** dê dois cliques em `iniciar.bat`.
**Linux/macOS:** rode `./iniciar.sh`.

Na primeira vez, o script cria o ambiente Python, instala as dependências, carrega os dados de exemplo e abre http://localhost:5000.

Manualmente:

```bash
python -m venv .venv
.venv\Scripts\activate          # Windows  (Linux/macOS: source .venv/bin/activate)
pip install -r requirements.txt
python importar_planilha.py --json dados/dados_iniciais.json
python app.py
```

Para testar com a planilha de exemplo, copie `exemplo/CONTROLE_PAGAMENTOS_EXEMPLO.xlsx` para a pasta do projeto com o nome `CONTROLE_PAGAMENTOS_TI.xlsx` (ou crie um `planilha.txt` com o caminho completo da planilha).

**Na rede:** abra pelo `iniciar_rede.bat` (ou `python app.py --host 0.0.0.0`), libere a porta 5000 no firewall e acesse `http://<nome-ou-IP-do-computador>:5000`.
**Senha:** defina a variável `PLANNER_SENHA` antes de iniciar; o navegador pede usuário (qualquer um) e senha.

## Planilha de controle

- **LANÇAMENTOS &lt;ano&gt;:** uma linha por fornecedor, com NOTA e VALOR de cada mês. `N/A` no VALOR = mês sem cobrança. Cores: cinza = aguardando nota, amarelo = vence em até 10 dias, verde = nota lançada, laranja = adiantamento aguardando nota.
- **FORNECEDORES:** o cadastro. O código (F001, F002…) liga a planilha ao painel. Para um fornecedor novo, use a primeira linha vazia e o "Próximo código livre".
- **LISTAS:** opções das listas suspensas.
- As abas são protegidas (sem senha) contra inserir, apagar e ordenar linhas, o que desalinharia cadastro e lançamentos.

Regras da leitura: a planilha prevalece sobre o painel; o que foi lançado pelo painel aparece como "falta na planilha" até ser copiado (o painel mostra a aba e a célula e tem o botão **Copiar para a planilha**); leituras que removeriam muitos itens de uma vez pedem confirmação; o banco é copiado para `dados/backup_sync` antes de qualquer remoção. Nada é gravado na planilha durante a leitura.

```bash
python sincronizar_planilha.py --conferir           # mostra o que mudaria, sem gravar
python exportar_planilha.py --ano 2026 --saida CONTROLE_PAGAMENTOS_TI.xlsx   # gera a planilha a partir do banco
python exportar_planilha.py --ano 2027 --adicionar  # ano novo: cria a aba LANÇAMENTOS 2027 (planilha fechada)
python exportar_planilha.py --atualizar             # atualiza planilhas de versões anteriores
```

## Regras dos avisos

- O vencimento cai no **dia** cadastrado (ou no último dia, em meses mais curtos).
- O próximo vencimento é o primeiro mês, desde o início da cobrança, sem nota lançada. Depois do dia, fica como **Aguardando nota**.
- Resolvem o mês: nota lançada (número + valor), `N/A`, `PAGO`, `s/ registro`, `CONTESTADA`, ou adiantamento.
- Fornecedores inativos ou sem dia de vencimento não entram nos avisos.

As regras ficam em `planner/regras.py` e se repetem em `templates/index.html`.

## Avisos por e-mail

```bash
python avisos.py            # mostra os avisos de hoje no terminal
python avisos.py --email    # envia por e-mail
```

Variáveis: `SMTP_HOST`, `SMTP_PORT` (587), `SMTP_USUARIO`, `SMTP_SENHA`, `AVISO_DE`, `AVISO_PARA` (vários separados por vírgula).

## API

| Método | Rota | Uso |
|---|---|---|
| GET | `/api/planner` | Fornecedores com os pagamentos |
| PATCH | `/api/fornecedores/<id>` | Cria/altera um fornecedor; `{"pag": {"2026-11": {"nf": "1234", "v": 99.9}}}` lança a nota do mês e `null` desfaz |
| GET | `/api/avisos?hoje=AAAA-MM-DD` | Aguardando nota e vencendo em até 10 dias |
| GET | `/api/planilha` | Situação da leitura da planilha |

## Estrutura

```
app.py                    servidor Flask e API
planner/regras.py         vencimentos e faixas de aviso
planner/db.py             banco SQLite (dados/planner.db)
planner/planilha.py       leitura, geração e atualização da planilha Excel
templates/index.html      o painel (HTML, CSS e JS)
importar_planilha.py      importa uma planilha antiga ou o JSON de dados iniciais
exportar_planilha.py      gera a planilha / cria a aba do ano seguinte
sincronizar_planilha.py   lê a planilha pela linha de comando
avisos.py                 avisos no terminal / por e-mail
dados/dados_iniciais.json dados fictícios de exemplo
exemplo/                  planilha de exemplo (dados fictícios)
tests/                    python -m unittest discover -s tests
```

## Testes

```bash
python -m unittest discover -s tests
```

Eles também rodam no GitHub a cada envio de código (aba **Actions**).
