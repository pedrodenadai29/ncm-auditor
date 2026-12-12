# PROJECT_CONTEXT — Auditoria Assistida de NCM/TIPI

## Baseline

- Fonte: pasta `facchini-ncm-auditor` de PROJETOS DIGITAIS.
- Arquivo principal: `script.py`.
- Runtime: Python.
- Entrada padrão: `NCM.xlsx`.
- Saída padrão: `NCM_Auditado_Resultado.xlsx`.

## Finalidade

Apoiar a revisão de códigos NCM em itens de uma planilha, comparando descrições com o catálogo NCM/TIPI e apresentando candidatos ordenados para análise fiscal humana.

## Arquitetura

- Leitura de Excel com openpyxl.
- Normalização de texto e expansão de abreviações técnicas.
- Índice TF-IDF por caracteres (n-gramas de 3 a 5) e similaridade de cosseno.
- Similaridade fuzzy com RapidFuzz.
- Pontuação adicional por NCM FACCHINI existente, ClassFis do cliente, tipo de item, sinais técnicos, âncoras fiscais e termos automotivos.
- Seleção das três opções mais bem ranqueadas.
- Exportação Excel formatada com justificativa e indicadores heurísticos.

## Contrato de entrada

A pasta de trabalho precisa conter:
- `Tabela Completa`: catálogo com NCM e descrição; EX opcional.
- `Tabela a Tratar`: item, descrição, tipo (C/F), razão, ClassFis, NCM FACCHINI e Check, com aliases tratados pelo código.

## Saída

A aba `Auditoria NCM` apresenta os dados originais, descrições de referência, três opções de correção, graus de confiança heurísticos e justificativa da primeira opção.

## Limites

A pontuação de confiança é uma escala interna de ordenação, não uma probabilidade estatística. O programa não determina classificação fiscal definitiva e não altera o cadastro mestre. A decisão exige avaliação profissional das características, função, aplicação, regras gerais e notas legais da NCM/TIPI.

## Dados

Os arquivos de entrada e saída da pasta de origem foram excluídos do repositório por poderem conter catálogo e registros de produtos corporativos. O operador deve fornecer localmente uma cópia autorizada e atualizada de `NCM.xlsx`.
