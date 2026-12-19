# Código de análise: consumo de água na Região Metropolitana de Aracaju

Material suplementar do artigo "Consistência dos dados do SNIS e cenários de demanda de água na Região Metropolitana de Aracaju (2007 a 2022)".

## Conteúdo
- `analise_rma.py`: auditoria da base do SNIS, recálculo de IN022 e IN049, validação temporal de seis modelos (divisão fixa e origem deslizante), Figuras 1 a 4 e planilha de auditoria.
- `fig_poxim.py`: Figura 5 (volume útil da Barragem do Poxim, 2019 a 2026).
- `SHA256_entradas.txt`: códigos SHA-256 dos arquivos de entrada usados.

## Requisitos
Python 3.10 ou superior com pandas, numpy, matplotlib e openpyxl.

## Como reproduzir
```
python analise_rma.py --entrada Diagnostico_Preliminar_SNIS_RMA_1995_2022.xlsx --saida saida/
python fig_poxim.py Tratamento_Base_SERhidro_Poxim_2019_2026.xlsx saida/Fig5_poxim.png
```
Os arquivos de entrada são derivados de: SNIS, Série Histórica (https://app4.cidades.gov.br/serieHistorica/) e SERhidro/SEMAC (boletim da Barragem Sindicalista Jaime Umbelino de Souza). Confira o SHA-256 em `SHA256_entradas.txt`.

## Convenções
AG006, AG010, AG018, AG019 e AG024 em 1.000 m³/ano; m³/dia = valor x 1.000 / 365. Nenhum valor ausente é imputado e nenhuma ocorrência da auditoria é corrigida ou excluída.

## Licença
Definir antes do depósito (sugestão: MIT para o código).
