# Samples

Arquivos de exemplo fictícios para testar a ferramenta sem precisar de dados reais.

## Conteúdo

| Arquivo | Descrição |
|---------|-----------|
| `sample_registry.xlsx` | Cadastro fictício de 8 usuários (mistura de Ativos/Inativos, com e sem data término) |
| `sample_access_report.pdf` | *Não incluído* — veja seção abaixo |

---

## Por que não há PDF de exemplo?

Gerar um PDF programático cuja extração de tabelas com `pdfplumber` produza resultado idêntico ao de um PDF de origem real exige bibliotecas adicionais (ex: `reportlab`) e ajuste fino de layout. Para manter o projeto enxuto, optamos por **não comitar** um PDF gerado.

### Para testar com PDF real

Use qualquer PDF que siga o formato documentado no [README principal](../README.md#formato-esperado-dos-arquivos):

- **Página 1**: ignorada (página de sumário)
- **Páginas 2+**: tabela com 2 colunas — `Data` (DD/MM/YYYY) e `ID`

### Conteúdo sugerido para um PDF de teste

Crie um PDF (Word → exportar PDF, Google Docs, ou ferramenta similar) com a seguinte tabela na **página 2**:

| Data       | ID      |
|------------|---------|
| 15/03/2026 | USR001  |
| 16/03/2026 | USR001  |
| 17/03/2026 | USR002  |
| 18/03/2026 | USR003  |
| 20/03/2026 | USR007  |
| 22/03/2026 | USR008  |
| 25/03/2026 | USR999  |

Adicione qualquer texto na página 1 (sumário, capa). A ferramenta ignora tudo da página 1.

---

## Resultado esperado

Com `sample_registry.xlsx` + um PDF construído como acima, a auditoria deve identificar:

- **Regulares**: `USR001`, `USR002` (ativos)
- **Irregulares**: `USR003` (inativo, acessou após término), `USR007` (sem data término definida)
- **Não encontrados**: `USR999` (sem cadastro)
- **Ignorado**: `USR008` (apenas se `IGNORE_STATUS_VALUES = ["excecao"]` estiver configurado)
