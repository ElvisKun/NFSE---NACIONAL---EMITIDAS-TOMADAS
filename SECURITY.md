# Política de segurança

## O que NÃO deve ser publicado

Este repositório foi pensado para conter **apenas código-fonte**. Nunca faça commit ou upload de:

- Certificados digitais (`.pfx`, `.p12`, `.cer`, `.key`)
- Senhas de certificado ou tokens de API
- Pasta `DOWNLOADS/` (XML, PDF e Excel com dados de empresas e terceiros)
- Pasta `CERTIFICADOS/`

O arquivo `.gitignore` já bloqueia esses itens, mas revise sempre antes de `git push`.

## Boas práticas

1. Passe a senha com `--senha` em vez de incluí-la no nome do arquivo.
2. Em tarefas agendadas, use variáveis de ambiente ou cofre de senhas do sistema operacional.
3. Restrinja permissões da pasta `CERTIFICADOS/` no Windows (somente seu usuário).
4. Faça backup dos certificados em local seguro, separado do repositório Git.

## Reportar vulnerabilidades

Se encontrar um problema de segurança no código (ex.: exposição acidental de credenciais em logs), abra uma [Issue privada](https://github.com/ElvisKun/NFSE---NACIONAL---EMITIDAS-TOMADAS/security/advisories/new) no GitHub ou entre em contato pelo perfil do repositório.

Não publique senhas, certificados ou dados fiscais reais em Issues públicas.
