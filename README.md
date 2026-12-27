# Meu planejamento

App instalável (PWA) de planejamento semanal. O código é público; **os dados não ficam aqui**.
Os eventos são lidos do Google Agenda de quem entra (permissão `calendar.readonly`). Criar e apagar
eventos pelo app pede `calendar.events`, só na primeira vez que se salva algo na Agenda.
Marcas de feito e itens novos vivem numa planilha "Planejamento (app)" no Google Drive dessa pessoa,
e no Drive o app só enxerga arquivos que ele mesmo criou (permissão `drive.file`).

- `config.js`: ID do cliente OAuth do Google.
- `app.js`: calendário (mês, dia, agenda em lista, rotina (hábitos e listas), estatísticas da rotina, semana, ano, busca); `moon.js`: fases da lua calculadas no aparelho.
- Previsão do tempo (opcional): [Open-Meteo](https://open-meteo.com/), com a localização arredondada.
- Publicação: GitHub Pages, branch `main`, pasta raiz.
