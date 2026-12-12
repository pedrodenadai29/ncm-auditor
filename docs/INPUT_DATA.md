# Contrato da planilha NCM.xlsx

O programa espera um arquivo Excel com duas abas.

## Tabela Completa

Colunas obrigatórias identificadas por cabeçalho:
- `NCM`
- `DESCRICAO` (ou cabeçalho iniciado por DESCRICAO)

Coluna opcional:
- `EX`

O catálogo precisa conter códigos NCM de oito dígitos, além das descrições de posição e capítulo quando disponíveis.

## Tabela a Tratar

Cabeçalhos reconhecidos:
- `ITEM`
- `DESCITEM`
- `CF`
- `RAZAO`
- `CLASSFIS`
- `NCMFACCHINI`
- `CHECK`

A detecção do cabeçalho procura as colunas obrigatórias nas primeiras 30 linhas. O programa preserva as linhas de origem e preenche descrições/tipo repetidos dentro de cada item.

## Saída

O arquivo de saída padrão é `NCM_Auditado_Resultado.xlsx`, com uma aba `Auditoria NCM`.

## Dados de exemplo

Não há planilha corporativa de entrada ou resultado versionada. Utilize dados sintéticos para testar o fluxo e não publique planilhas reais com códigos ou descrições comerciais.
