# CME automatizado

Gera automaticamente, em PowerPoint, a apresentação semanal de arboviroses (dengue, chikungunya e zika) para o **Comitê de Monitoramento de Eventos (CME)** do Ministério da Saúde.

O script lê as bases do SINAN do ano corrente e do anterior, classifica casos prováveis, calcula os indicadores da semana (casos prováveis, incidência por 100 mil habitantes, óbitos confirmados e em investigação, variação em relação ao ano anterior) e os escreve diretamente nos marcadores de um modelo `.pptx` com o pacote `officer`. O que antes era preenchido à mão a cada semana passa a sair pronto em poucos segundos.

## Conteúdo

- `CME_atom.R` — script principal
- `CME.pptx` — modelo da apresentação, com marcadores nomeados (`SE`, `data`, `casos_provaveis`, `incidencia`, `obitos_investi` etc.)

**Pacotes:** `tidyverse`, `officer`, `rvg`, `janitor`, `lubridate`, `scales`

## Como usar

1. Ajuste, na seção *Parâmetros editáveis*, os caminhos das bases de dengue, chikungunya, zika e população, e a pasta de saída.
2. Execute o script; a apresentação da semana epidemiológica corrente é gravada na pasta de saída.

A técnica — marcadores nomeados no modelo + `officer::ph_location_label()` — serve para automatizar qualquer apresentação recorrente.
