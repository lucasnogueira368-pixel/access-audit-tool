# Access Audit Tool

Cruza um relatório de acessos (PDF) com um cadastro de usuários (Excel) para identificar acessos indevidos. Útil em rotinas de auditoria de compliance, controle de ACL, ou qualquer cenário onde você precisa validar **quem acessou** um sistema versus **quem deveria estar autorizado**.

> *Crosses an access log report (PDF) with a user registry (Excel) to flag unauthorized access. Useful for compliance audits, ACL reviews, and any scenario where you need to validate actual access against authorized access.*

---

## Funcionalidades

- 📄 **Extração automática** de logs de acesso a partir de PDFs tabulares
- 📊 **Match cruzado** com cadastro Excel (status ativo/inativo, datas de vigência)
- ⚠️ **Detecção de irregularidades**: IDs inativos que acessaram, IDs sem cadastro, acessos fora do período autorizado
- 🔍 **Busca global** de IDs órfãos em todas as abas da planilha
- 📥 **Relatório Excel formatado** com 4 abas: Resumo, Irregulares, Não Encontrados, Regulares
- 🖥️ **Interface gráfica** simples (Tkinter) — auto-detecta arquivos na pasta
- 📦 **Build standalone** via PyInstaller (gera `.exe` único)

---

## Como funciona

```
┌─────────────────────┐         ┌─────────────────────┐
│  Relatório de       │         │  Cadastro de        │
│  Acessos (PDF)      │         │  Usuários (Excel)   │
│  Data | ID          │         │  Nome|Email|ID|...  │
└──────────┬──────────┘         └──────────┬──────────┘
           │                               │
           └───────────┬───────────────────┘
                       │
                       ▼
            ┌──────────────────────┐
            │   Audit Engine       │
            │  Match + Validação   │
            └──────────┬───────────┘
                       │
                       ▼
            ┌──────────────────────┐
            │  Auditoria_*.xlsx    │
            │  • Resumo            │
            │  • Irregulares       │
            │  • Não Encontrados   │
            │  • Regulares         │
            └──────────────────────┘
```

---

## Instalação

```bash
# Clonar
git clone https://github.com/<seu-usuario>/<nome-do-repo>.git
cd <nome-do-repo>

# Dependências
pip install -r requirements.txt
```

Requer **Python 3.9+**.

---

## Uso

### Modo gráfico (recomendado)

```bash
python audit.py
```

1. Coloque o PDF e o Excel na mesma pasta do script
2. A interface auto-detecta os arquivos
3. Clique em **Processar Auditoria**
4. O relatório `Auditoria_*.xlsx` é gerado e aberto automaticamente

### Build standalone (.exe)

```bash
pyinstaller --onefile --windowed --name "AccessAudit" audit.py
```

O executável final fica em `dist/AccessAudit.exe`. Coloque na mesma pasta dos PDFs/Excels e clique pra rodar.

---

## Formato esperado dos arquivos

### PDF — Relatório de Acessos

- **Página 1**: relatório sintético (ignorada na extração)
- **Páginas 2+**: tabelas com 2+ colunas, sendo:
  - Coluna 1: `Data` (formato `DD/MM/YYYY`)
  - Coluna 2: `ID` (string alfanumérica)

### Excel — Cadastro de Usuários

Aba selecionada conforme `SHEET_NAME_HINTS` (ou primeira aba se vazio). Colunas esperadas:

| Coluna | Conteúdo |
|--------|----------|
| A | Nome |
| B | E-mail |
| C | ID (chave primária) |
| D | Status (`Ativo`, `Inativo`, etc.) |
| G | Data Início (datetime) |
| H | Data Término (datetime) |
| I | OBS (observações) |

> Veja [`samples/`](samples/) para exemplo concreto.

---

## Configuração

As constantes no topo de [`audit.py`](audit.py) controlam o comportamento de auto-detecção:

```python
# Quando houver múltiplos PDFs, prefira o que começa com este prefixo
PDF_NAME_HINT_PREFIX = ""

# Quando houver múltiplos Excels, prefira o primeiro cujo nome contenha algum destes termos
EXCEL_NAME_HINTS = []

# Aba do Excel: a primeira cujo nome contenha TODOS estes termos
SHEET_NAME_HINTS = []

# Status/OBS a ignorar na auditoria (ex: ["excecao", "isento"])
IGNORE_STATUS_VALUES = []
```

Para uso recorrente com nomes específicos, edite estas constantes diretamente no arquivo.

---

## Lógica de Auditoria

Para cada ID que acessou (vindo do PDF):

| Caso | Resultado |
|------|-----------|
| ID não está no cadastro | → `Não Encontrado` |
| ID com status em `IGNORE_STATUS_VALUES` | → ignorado |
| Status `Ativo` | → `Regular` |
| Status diferente de Ativo + acesso após `Data Término` | → `Irregular` |
| Status diferente de Ativo + sem `Data Término` | → `Irregular` |

---

## Stack

- **[pdfplumber](https://github.com/jsvine/pdfplumber)** — extração de tabelas de PDF
- **[openpyxl](https://openpyxl.readthedocs.io/)** — leitura/escrita de XLSX
- **Tkinter** — UI nativa (vem com Python)
- **[PyInstaller](https://pyinstaller.org/)** — empacotamento standalone (opcional)

---

## Licença

MIT — veja [LICENSE](LICENSE).
