# Libre Code

Расширение для LibreOffice, через которое Claude Code читает и правит открытый документ, таблицу или презентацию прямо на экране. API-ключ не нужен.

## Установка

Нужны Linux, LibreOffice из Flatpak, Python 3 и [Claude Code](https://claude.com/claude-code). Закройте LibreOffice и выполните:

```sh
git clone https://github.com/BooperFlow/libre-code
./libre-code/install.sh
```

## Использование

Откройте документ и нажмите кнопку **Claude** на панели инструментов (или Сервис → Дополнения → Claude). В окне чата напишите, что сделать: «исправь ошибки», «посчитай итоги по столбцам», «добавь слайд с выводами». Правки отменяются через Ctrl+Z, сохраняете документ вы сами.

Из чата Claude может менять только этот документ: команды на компьютере и файлы ему недоступны.

То же самое работает из терминала: запустите `claude` и попросите изменить открытый документ.

## Gemini и ChatGPT

Инструменты расширения можно подключить и к другим CLI, запросы к ним пишутся в терминале:

```sh
gemini mcp add -s user libreoffice python3 ~/.local/share/libre-code/mcp_server.py
codex mcp add libreoffice -- python3 ~/.local/share/libre-code/mcp_server.py
```

## Обновления

При запуске LibreOffice расширение проверяет последний релиз в этом репозитории и само устанавливает новую версию. Она начинает работать со следующего запуска. Результат последней проверки записан в `~/.local/share/libre-code/update.log`.

Выпустить новую версию: `./release.sh 1.2.0`.
