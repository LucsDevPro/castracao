# Painel de animais castrados · UVZ Ponta Porã

A planilha fica no Google Drive (não vai para este repositório). A cada hora, e quando você clicar em Actions → Atualizar dados → Run workflow, o GitHub baixa a planilha, gera `data.json` e o site atualiza.

Configuração única: Settings → Secrets and variables → Actions → New repository secret, nome `PLANILHA_ID`, valor = o código do link do Drive (o trecho entre `/d/` e `/edit`).

CPF, endereço e nome do responsável nunca entram no `data.json`.
