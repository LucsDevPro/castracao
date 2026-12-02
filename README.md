# Painel de animais castrados · UVZ Ponta Porã

Painel da UVZ (Unidade de Vigilância em Zoonoses) com os números de castração. A planilha fica no Google Drive (não vai para este repositório). A cada hora, e quando você clicar em Actions → Atualizar dados → Run workflow, o GitHub baixa a planilha, gera `data.json` e os relatórios em `relatorio/` (PDF e Excel) e o site atualiza.

Configuração única: Settings → Secrets and variables → Actions → New repository secret, nome `PLANILHA_ID`, valor = o código do link do Drive (o trecho entre `/d/` e `/edit`).

Apenas animais castrados entram no site. CPF e endereço nunca entram no `data.json` nem nos relatórios.
