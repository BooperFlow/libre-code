# Libre Code

Расширение для LibreOffice Writer, через которое Claude Code читает и правит открытый документ прямо на экране. API-ключ не нужен.

## Установка

Нужны Linux, LibreOffice из Flatpak, Python 3 и [Claude Code](https://claude.com/claude-code). Закройте LibreOffice и выполните:

```sh
git clone https://github.com/BooperFlow/libre-code
./libre-code/install.sh
```

Затем откройте документ, запустите `claude` и попросите, например: «исправь ошибки в документе».

## Обновления

При запуске LibreOffice расширение проверяет последний релиз в этом репозитории и само устанавливает новую версию. Она начинает работать со следующего запуска. Результат последней проверки записан в `~/.local/share/libre-code/update.log`.

Выпустить новую версию: `./release.sh 1.2.0`.
