# NFSe Nacional — Download em lote via API ADN

Ferramenta em Python para **contadores e empresas** que precisam baixar NFSe do **Portal Nacional** de forma automatizada, sem navegador, CAPTCHA ou automação frágil de tela.

Utiliza a **API ADN** (Ambiente de Dados Nacional) com certificado digital A1, organiza XML e PDF por empresa/competência e gera planilhas Excel completas com retenções.

[![Python 3.10+](https://img.shields.io/badge/python-3.10+-blue.svg)](https://www.python.org/downloads/)
[![Licença MIT](https://img.shields.io/badge/licença-MIT-green.svg)](LICENSE)

---

## Recursos

- Download em lote de **NFSe emitidas e tomadas** via API ADN
- Suporte a **múltiplos certificados** (várias empresas na mesma execução)
- Salvamento de **XML + PDF** (oficial ou DANFSe local como fallback)
- Detecção e registro de **eventos de cancelamento**
- **Planilhas Excel** com retenções (IRRF, CSLL, PIS, COFINS, INSS/CP, ISS)
- Filtros por **competência** ou **período de emissão**
- Retentativas automáticas em falhas de rede (HTTP 429/5xx)
- Índice local de chaves para evitar re-download desnecessário

---

## Como funciona

```mermaid
flowchart LR
    A[Certificado A1] --> B[MAIN.py]
    B --> C[API ADN / DFe]
    C --> D[XML NFSe]
    D --> E[PDF oficial]
    D --> F[DANFSE.py fallback]
    D --> G[PLANILHA.py]
    E --> H[Pasta DOWNLOADS]
    F --> H
    G --> I[Excel emitidas / tomadas]
```

| Módulo | Responsabilidade |
|--------|------------------|
| `MAIN.py` | Sincroniza DFe, classifica emitidas/tomadas, salva arquivos e orquestra o fluxo |
| `DANFSE.py` | Enriquece o XML com retenções e gera PDF local quando o oficial não está disponível |
| `PLANILHA.py` | Consolida todos os XMLs da pasta em planilhas Excel formatadas |

---

## Requisitos

| Item | Detalhe |
|------|---------|
| **Python** | 3.10 ou superior |
| **Certificado** | A1 válido (`.pfx` ou `.p12`) com CNPJ da empresa |
| **Sistema** | Windows, Linux ou macOS |
| **Rede** | Acesso à API ADN (`adn.nfse.gov.br`) |

---

## Instalação

### 1. Clone o repositório

```bash
git clone https://github.com/ElvisKun/NFSE---NACIONAL---EMITIDAS-TOMADAS.git
cd NFSE---NACIONAL---EMITIDAS-TOMADAS
```

### 2. Crie um ambiente virtual (recomendado)

**Windows (PowerShell):**

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

**Linux / macOS:**

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

### 3. Prepare as pastas locais

```text
projeto/
├── MAIN.py
├── DANFSE.py
├── PLANILHA.py
├── CERTIFICADOS/          ← coloque seus .pfx / .p12 aqui
└── DOWNLOADS/             ← criada automaticamente (saída)
```

> **Importante:** `CERTIFICADOS/` e `DOWNLOADS/` **não fazem parte** deste repositório. Nunca envie certificados ou dados de clientes para o GitHub.

---

## Uso rápido

Coloque um ou mais certificados em `CERTIFICADOS/` e execute:

```bash
python MAIN.py
```

Com certificado e senha explícitos:

```bash
python MAIN.py --cert CERTIFICADOS/minha-empresa.pfx --senha "SUA_SENHA"
```

---

## Exemplos

### Filtrar por competência (backfill mensal)

```bash
python MAIN.py --competencia 05/2026
```

### Filtrar por período de emissão

```bash
python MAIN.py --emissao-de 01/05/2026 --emissao-ate 31/05/2026
```

### Ambiente de homologação

```bash
python MAIN.py --ambiente homologacao
```

### Reprocessar PDFs locais (sem sincronizar DFe)

Útil quando o PDF oficial falhou antes e você quer tentar novamente:

```bash
python MAIN.py --somente-retry-pdf-local
```

### Forçar re-download de notas já salvas

```bash
python MAIN.py --forcar
```

### Executar sem gerar Excel

```bash
python MAIN.py --sem-excel
```

---

## Referência de parâmetros

| Parâmetro | Descrição | Padrão |
|-----------|-----------|--------|
| `--cert` | Caminho do certificado `.pfx` / `.p12` | Todos em `CERTIFICADOS/` |
| `--senha` | Senha do certificado | Extraída do nome do arquivo* |
| `--competencia` | Filtro `MM/AAAA` | Sem filtro |
| `--emissao-de` | Data inicial de emissão `DD/MM/AAAA` | Sem filtro |
| `--emissao-ate` | Data final de emissão `DD/MM/AAAA` | Sem filtro |
| `--sem-filtro-emissao` | Ignora filtro de emissão configurado no código | — |
| `--ambiente` | `producao` ou `homologacao` | `producao` |
| `--saida` | Pasta de destino | `DOWNLOADS/` |
| `--nsu-inicial` | NSU inicial na consulta DFe | `0` |
| `--max-paginas` | Limite de páginas ADN por execução | `500` |
| `--forcar` | Rebaixa notas já existentes | desligado |
| `--sem-excel` | Não gera planilhas ao final | desligado |
| `--somente-retry-pdf-local` | Só atualiza PDFs locais pendentes | desligado |
| `--pdf-tentativas` | Tentativas de PDF oficial por nota | `3` |
| `--pdf-intervalo` | Pausa entre tentativas de PDF (s) | `1.0` |
| `--dfe-tentativas` | Tentativas por página ADN | `3` |
| `--dfe-intervalo` | Pausa entre retentativas ADN (s) | `2.0` |
| `--empresa-intervalo` | Pausa entre empresas/certificados (s) | `5.0` |

\* Se a senha estiver no nome do arquivo (ex.: `EMPRESA - minhasenha.pfx`), o script a detecta automaticamente. **Recomendamos usar `--senha`** por segurança.

---

## Estrutura de saída

```text
DOWNLOADS/
└── NOME DA EMPRESA/
    ├── _indice_chaves.json
    ├── NOME DA EMPRESA - Emitidas.xlsx
    ├── NOME DA EMPRESA - Tomadas.xlsx
    ├── Emitidas/
    │   └── 05.2026/
    │       ├── AUTORIZADA/
    │       │   ├── NFSE EMITIDA - ... .xml
    │       │   └── NFSE EMITIDA - ... .pdf
    │       └── CANCELADA/
    └── Tomadas/
        └── ...
```

Cada nota gera par **XML + PDF**. PDFs gerados localmente recebem marcador `.pdf.local` até serem substituídos pelo oficial.

---

## Planilha Excel

As planilhas incluem, entre outras colunas:

- Data de emissão, competência, situação, chave de acesso
- Valor bruto, líquido, ISSQN e alíquota
- Retenções: IRRF, CSLL, PIS, COFINS, INSS/CP
- Descrição do serviço e município

Notas canceladas são destacadas em vermelho na coluna de situação.

---

## Solução de problemas

| Problema | O que fazer |
|----------|-------------|
| `Nenhum .pfx/.p12 em CERTIFICADOS` | Coloque certificados na pasta ou use `--cert` |
| HTTP 429 (muitas requisições) | Aumente `--empresa-intervalo` e `--dfe-intervalo` |
| PDF oficial indisponível | O script gera PDF local via `DANFSE.py` automaticamente |
| Senha incorreta | Use `--senha` explicitamente |
| Excel não gerado | Instale `pandas` e `xlsxwriter`: `pip install pandas xlsxwriter` |
| Nota não aparece | Verifique se o CNPJ do certificado é emitente ou tomador da NFSe |

---

## Segurança

- **Nunca** compartilhe certificados digitais (`.pfx`, `.p12`) ou senhas.
- **Nunca** faça commit da pasta `DOWNLOADS/` (contém dados fiscais de terceiros).
- Use `--senha` em scripts agendados em vez de embutir senha no nome do arquivo.
- Revogue e substitua certificados expostos acidentalmente.

Consulte também [SECURITY.md](SECURITY.md).

---

## Aviso legal

Este projeto é uma **ferramenta comunitária**, sem vínculo com o governo federal ou com o Portal Nacional da NFSe.

- Use por sua conta e risco.
- Valide sempre os arquivos baixados antes de usar em obrigações fiscais.
- A API ADN e os layouts podem mudar; reporte problemas abrindo uma [Issue](https://github.com/ElvisKun/NFSE---NACIONAL---EMITIDAS-TOMADAS/issues).

---

## Contribuindo

Sugestões, correções e melhorias são bem-vindas:

1. Faça um fork do repositório
2. Crie uma branch para sua alteração
3. Envie um Pull Request com descrição clara do que mudou

---

## Licença

Distribuído sob a licença [MIT](LICENSE). Uso livre, inclusive comercial, com atribuição.

---

## Autor

**ElvisKun** — compartilhado para auxiliar contadores e equipes fiscais no dia a dia com a NFSe Nacional.
