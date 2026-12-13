# Auditoria Assistida de NCM/TIPI

**Classificação:** ferramenta interna de apoio fiscal · **Visibilidade:** pública · **Branch principal:** `main`

## Visão geral

Ferramenta de linha de comando em Python para apoiar a revisão de classificações NCM em planilhas Excel. Compara descrições de itens com o catálogo NCM/TIPI, ranqueia candidatos e gera uma planilha de resultado com recomendações e justificativas.

## Funcionalidades

- Leitura do catálogo na aba `Tabela Completa` e dos itens na aba `Tabela a Tratar`.
- Identificação flexível de cabeçalhos e normalização de descrições.
- Preservação de códigos NCM como texto.
- Busca lexical por TF-IDF de caracteres, similaridade por tokens e fuzzy matching.
- Sinais técnicos, âncoras fiscais e termos automotivos na classificação de candidatos.
- Ranking de até três NCMs por item e geração de justificativas.
- Processamento em lotes e exportação Excel formatada.

## Tecnologias e arquitetura

Python 3.10+, Pandas, NumPy, openpyxl, SciPy, scikit-learn/TF-IDF e RapidFuzz. A ferramenta processa planilhas localmente; não foi identificado serviço web ou banco centralizado.

## Requisitos e execução

Crie e ative um ambiente virtual Python:

```bash
python -m venv .venv
# Windows
.venv\Scripts\activate
# Linux/macOS
source .venv/bin/activate
```

Instale as dependências e execute a ferramenta:

```bash
python -m pip install pandas openpyxl scikit-learn rapidfuzz numpy scipy
python script.py
```

**Nota de instalação:** na versão atual, `requirements.txt` contém o comando de instalação completo, não uma lista de dependências no formato esperado por `pip install -r requirements.txt`. Utilize o comando acima até que o manifesto seja corrigido.

Parâmetros disponíveis:

```bash
python script.py --input NCM.xlsx --output NCM_Auditado_Resultado.xlsx --batch-size 100
```

## Dados de entrada e resultado

A entrada padrão é `NCM.xlsx`, com as abas `Tabela Completa` e `Tabela a Tratar`. A saída padrão é `NCM_Auditado_Resultado.xlsx`, com a aba `Auditoria NCM`, dados originais, opções ranqueadas e justificativas.

A escala de confiança é heurística; não representa probabilidade estatística de acerto nem decisão fiscal automática. A classificação definitiva exige análise técnica das regras e notas legais aplicáveis por profissional habilitado.

## Dados, segurança e privacidade

Os arquivos operacionais de entrada e saída não são distribuídos. Utilize localmente uma cópia autorizada e atualizada do catálogo e da base a tratar. Não versione planilhas com códigos, descrições ou informações comerciais de clientes e produtos.

## Testes e documentação

Consulte `PROJECT_CONTEXT.md`, `CHANGELOG.md` e `docs/INPUT_DATA.md`.
