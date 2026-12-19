# Código de análise: consumo de água na Região Metropolitana de Aracaju

Material suplementar do artigo "Consistência dos dados do SNIS e cenários de demanda de água na Região Metropolitana de Aracaju (2007 a 2022)".

## Conteúdo
- `analise_rma.py`: auditoria da base do SNIS, recálculo de IN022 e IN049, validação temporal de seis modelos (divisão fixa e origem deslizante), Figuras 1 a 4 e planilha de auditoria.
- `fig_poxim.py`: Figura 5 (volume útil da Barragem do Poxim, 2019 a 2026).
- `dados/`: arquivos de entrada (extração original do SNIS, planilha de diagnóstico e boletins do SERhidro/SEMAC compilados).
- `SHA256_entradas.txt`: códigos SHA-256 dos arquivos de entrada.
- `LICENSE`: licença MIT.

## Requisitos
Python 3.10 ou superior com pandas, numpy, matplotlib e openpyxl.

## Como reproduzir
```
python analise_rma.py --entrada dados/Diagnostico_Preliminar_SNIS_RMA_1995_2022.xlsx --saida saida/
python fig_poxim.py dados/Tratamento_Base_SERhidro_Poxim_2019_2026.xlsx saida/Fig5_poxim.png
```
Para conferir os arquivos de entrada: `sha256sum dados/*` e comparar com `SHA256_entradas.txt`.

## Fontes dos dados
- SNIS, Série Histórica: https://app4.cidades.gov.br/serieHistorica/ (extração de 3 de dezembro de 2026).
- SERhidro/SEMAC, boletins de monitoramento de reservatórios (Barragem Sindicalista Jaime Umbelino de Souza): https://portais.semac.se.gov.br/portalrecursoshidricos/

## Convenções
AG006, AG010, AG018, AG019 e AG024 em 1.000 m³/ano; m³/dia = valor x 1.000 / 365. Nenhum valor ausente é imputado e nenhuma ocorrência da auditoria é corrigida ou excluída.

## Licença
MIT (ver `LICENSE`).
