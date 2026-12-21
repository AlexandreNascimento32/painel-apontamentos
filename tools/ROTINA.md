# Atualização diária do painel (09:30, horário de Fortaleza)

1. No Google Drive, procurar a planilha de apontamentos mais recente:
   `title contains 'Apontamentos_' and not title contains 'TESTE' and trashed = false`, ordenada por `modifiedTime desc`.
   Usar só arquivos `.xlsm`/`.xlsx` (planilha Excel). Pegar o primeiro.
2. Comparar `id` e `modifiedTime` com `tools/ultima_planilha.json`. Se forem iguais, não há planilha nova: parar.
3. Baixar com `download_file_content` (o conteúdo é salvo num arquivo `.bin`; copiar para `planilha.xlsm` no scratchpad).
4. Rodar:
   - `python3 -I tools/extrair.py <planilha.xlsm> <dados.json>`
   - `python3 -I tools/atualizar.py <dados.json> index.html <título da planilha sem extensão>`
5. Abrir `index.html` no Playwright (chromium) e confirmar que não há erro de página e que o resumo aparece.
6. Atualizar `tools/ultima_planilha.json` (id, título, modifiedTime, data da execução).
7. Commit e push na `main`:
   `git -c user.name="AlexandreNascimento32" -c user.email="AlexandreNascimento32@users.noreply.github.com" commit -am "Atualização diária: <título> (até dd/mm)"`
   `git -c push.negotiate=true push origin main`
