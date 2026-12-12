# Auditoria Assistida de NCM/TIPI

Ferramenta de linha de comando em Python para apoiar a revisão de classificações NCM em planilhas Excel. O programa compara descrições de itens com o catálogo NCM/TIPI fornecido, classifica candidatos e gera uma planilha de resultado com até três recomendações e justificativas.

## Funcionalidades

- Leitura do catálogo NCM na aba `Tabela Completa`.
- Leitura dos itens a revisar na aba `Tabela a Tratar`.
- Identificação flexível das linhas de cabeçalho.
- Normalização de descrições, expansão de abreviações e preservação dos códigos NCM como texto.
- Busca lexical por TF-IDF de caracteres e similaridade por tokens.
- Aplicação de sinais técnicos, âncoras fiscais e termos automotivos na classificação de candidatos.
- Ranking de até três NCMs candidatos por item.
- Geração de justificativas, indicadores heurísticos de confiança e formatação do Excel de saída.
- Processamento em lotes com indicação de progresso.

## Requisitos

- Python 3.10 ou superior recomendado.
- Dependências listadas em `requirements.txt`.

Instale as dependências:

```bash
python -m venv .venv
# Windows
.venv\\Scripts\\activate
# Linux/macOS
source .venv/bin/activate

pip install -r requirements.txt
```

## Formato da planilha de entrada

Por padrão, o programa procura `NCM.xlsx` na mesma pasta de `script.py`. O arquivo deve conter:

### Aba `Tabela Completa`

Catálogo NCM/TIPI com cabeçalhos identificáveis de `NCM` e `DESCRICAO`. A coluna `EX` é opcional e permite priorizar a descrição-base quando estiver vazia.

### Aba `Tabela a Tratar`

A rotina identifica as colunas equivalentes a:

- `ITEM`
- `DESCITEM`
- `CF`
- `RAZAO`
- `CLASSFIS`
- `NCMFACCHINI`
- `CHECK`

As linhas são preservadas. O código preenche descrições repetidas dentro do mesmo item e normaliza os códigos para comparação.

## Executar

```bash
python script.py
```

Parâmetros disponíveis:

```bash
python script.py --input NCM.xlsx --output NCM_Auditado_Resultado.xlsx --batch-size 100
```

- `--input`: caminho do arquivo Excel de entrada.
- `--output`: caminho do arquivo Excel de saída.
- `--batch-size`: quantidade de linhas processadas por lote de progresso.

## Resultado

O arquivo `NCM_Auditado_Resultado.xlsx` contém a aba `Auditoria NCM`, com dados originais, descrições localizadas, três opções de correção, graus heurísticos de confiança e justificativa da primeira opção.

A escala de confiança é um indicador interno de ranqueamento. **Não representa probabilidade estatística de acerto nem decisão fiscal automática.** A classificação definitiva exige análise da composição, função, aplicação, Regras Gerais de Interpretação e Notas Legais da NCM/TIPI por profissional habilitado.

## Dados e segurança

Os arquivos operacionais `NCM.xlsx` e `NCM_Auditado_Resultado.xlsx` não são distribuídos neste repositório. Disponibilize localmente uma cópia autorizada e atualizada do catálogo e da base a tratar. Não versione planilhas com códigos, descrições ou informações comerciais de clientes e produtos.

Consulte `PROJECT_CONTEXT.md` para o desenho técnico e `CHANGELOG.md` para o histórico desta importação.
