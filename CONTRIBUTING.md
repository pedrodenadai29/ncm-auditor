# Contribuição e fluxo Git

Este repositório segue o padrão de governança dos projetos de Engenharia de Processos.

## Branches

- `main`: branch principal e referência estável do projeto.
- `feature/<escopo>`: novas funcionalidades.
- `fix/<escopo>`: correções.
- `hotfix/<escopo>`: correções urgentes.
- `docs/<escopo>`: documentação.
- `chore/<escopo>`: manutenção, configuração e organização.

Toda branch de trabalho deve partir de `main`. Ao concluir, integrar as alterações em `main` após revisão e validação. Não reescrever o histórico compartilhado nem executar force-push sem autorização explícita.

## Commits

Utilize mensagens objetivas no padrão Conventional Commits:

- `feat:` funcionalidade.
- `fix:` correção.
- `docs:` documentação.
- `refactor:` refatoração sem mudança funcional pretendida.
- `test:` testes.
- `chore:` manutenção.
- `security:` correção de segurança.

## Qualidade e documentação

- Preserve os fluxos e contratos existentes.
- Execute os testes pertinentes e registre o que não puder ser executado.
- Atualize `README.md`, `PROJECT_CONTEXT.md` e `CHANGELOG.md` quando a mudança alterar uso, arquitetura, regras ou comportamento relevante.
- Não declare homologação ou validação de produção sem evidência.

## Dados e segurança

Não versionar credenciais, tokens, arquivos `.env`, configurações locais, bancos operacionais, backups, logs, dados pessoais, planilhas reais, exportações ou uploads. Utilize arquivos `.example` sem segredos e dados sintéticos para testes. Repositórios internos não devem ser tornados públicos sem autorização e revisão de conteúdo/histórico.
