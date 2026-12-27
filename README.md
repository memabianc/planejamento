# Meu planejamento

App instalável (PWA) de planejamento semanal. O código é público; **os dados não ficam aqui**.
Eles vivem numa planilha "Planejamento (app)" no Google Drive de quem entra, e o app só
enxerga arquivos que ele mesmo criou (permissão `drive.file`).

- `config.js`: ID do cliente OAuth do Google.
- `app.js`: calendário (mês, dia, semana, ano, busca); `moon.js`: fases da lua calculadas no aparelho.
- Previsão do tempo (opcional): [Open-Meteo](https://open-meteo.com/), com a localização arredondada.
- Publicação: GitHub Pages, branch `main`, pasta raiz.
