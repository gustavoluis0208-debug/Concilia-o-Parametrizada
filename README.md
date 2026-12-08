# Conciliacao bancaria

Concilia o razao com o extrato, lancamento por lancamento, e gera um relatorio de pendencias com diagnostico.

## Como usar o app

1. Envie a planilha (.xlsx).
2. Confira a etapa "Como ler a planilha": o app tenta reconhecer sozinho as abas, a linha de titulos e as colunas. Corrija o que for preciso.
3. Veja a "Prévia da leitura" e os avisos (sinal invertido, datas ilegiveis, linhas ignoradas).
4. Clique em Conciliar e baixe o relatorio.

Para planilhas com o mesmo layout, baixe o perfil de leitura (.json) na barra lateral e carregue de novo na proxima vez.

## Linha de comando

    python conciliar.py planilha.xlsx
    python conciliar.py planilha.xlsx perfil_leitura.json

Nunca envie planilhas reais para este repositorio.
