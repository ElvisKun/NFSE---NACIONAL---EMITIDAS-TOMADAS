# NFSe Nacional — Download em lote (API ADN)

Scripts em Python para baixar NFSe da **API ADN** (NFSe Nacional), gerar DANFSe local com retenções completas e exportar planilhas Excel.

## Requisitos

- Python 3.10+
- Certificado digital A1 (`.pfx` ou `.p12`) da empresa

## Instalação

```bash
pip install -r requirements.txt
```

## Estrutura de pastas

Coloque os certificados na pasta `CERTIFICADOS/` (não incluída neste repositório).  
Os arquivos baixados vão para `DOWNLOADS/` (também ignorada pelo Git).

```
.
├── MAIN.py
├── DANFSE.py
├── PLANILHA.py
├── CERTIFICADOS/     ← seus .pfx (local, não publicar)
└── DOWNLOADS/        ← XML, PDF e Excel gerados (local)
```

## Uso básico

Processar todos os certificados da pasta `CERTIFICADOS/`:

```bash
python MAIN.py
```

Com certificado e senha específicos:

```bash
python MAIN.py --cert CERTIFICADOS/empresa.pfx --senha "sua_senha"
```

Filtrar por competência (opcional):

```bash
python MAIN.py --competencia 05/2026
```

Filtrar por período de emissão:

```bash
python MAIN.py --emissao-de 01/05/2026 --emissao-ate 31/05/2026
```

Ambiente de homologação:

```bash
python MAIN.py --ambiente homologacao
```

Sem gerar Excel ao final:

```bash
python MAIN.py --sem-excel
```

## Módulos

| Arquivo | Função |
|---------|--------|
| `MAIN.py` | Sincroniza DFe na API ADN, salva XML/PDF, detecta cancelamentos |
| `DANFSE.py` | Gera PDF local com retenções federais/municipais do XML |
| `PLANILHA.py` | Gera Excel de emitidas e tomadas a partir dos XMLs salvos |

## Segurança

- **Nunca** publique certificados (`.pfx`/`.p12`) nem a pasta `DOWNLOADS/`.
- Prefira passar a senha com `--senha` em vez de embutir no nome do arquivo.

## Licença

Uso livre. Sem garantias.
