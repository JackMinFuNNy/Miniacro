# MiniAcro

Редактор PDF с пакетной обработкой, переименованием, печатями и конвертацией документов.

## Скачать программу

Выберите один архив и **распакуйте его целиком**. Python уже внутри. Все сборки сделаны из основной ветки `main`.

| Система | Загрузка | Как запустить |
| --- | --- | --- |
| Windows x64 | [Скачать ZIP](https://github.com/JackMinFuNNy/Miniacro/releases/latest/download/MiniAcro-Windows-x64.zip) | Откройте папку MiniAcro и дважды нажмите MiniAcro.exe. Оставьте рядом папку _internal. |
| Linux x64 | [Скачать TAR.GZ](https://github.com/JackMinFuNNy/Miniacro/releases/latest/download/MiniAcro-Linux-x64.tar.gz) | Откройте папку MiniAcro и запустите файл MiniAcro. Из терминала можно выполнить `./MiniAcro` в этой папке. |
| macOS, чип Apple M | [Скачать ZIP](https://github.com/JackMinFuNNy/Miniacro/releases/latest/download/MiniAcro-macOS-Apple-Silicon.zip) | Перетащите MiniAcro.app в «Программы» и откройте. |
| macOS, процессор Intel | [Скачать ZIP](https://github.com/JackMinFuNNy/Miniacro/releases/latest/download/MiniAcro-macOS-Intel.zip) | Перетащите MiniAcro.app в «Программы» и откройте. |

На Mac тип процессора указан в меню Apple → «Об этом Mac». На странице [последнего выпуска](https://github.com/JackMinFuNNy/Miniacro/releases/latest) есть все сборки и контрольные суммы SHA-256. Сборки без сертификата издателя и нотариального заверения Apple. При первом запуске Windows или macOS может показать предупреждение.

## Работа с файлами

- Перетащите PDF в окно или откройте его на вкладке редактора.
- Результаты пакетных операций по умолчанию попадают в папку MiniAcro в «Документах». Для каждой операции можно выбрать другую папку.
- Для PDF → DOCX всё необходимое включено. Для DOCX → PDF установите [LibreOffice](https://www.libreoffice.org/download/download-libreoffice/). На Windows и macOS можно выбрать Microsoft Word, если он установлен.
- Для Linux нужна графическая среда. В Ubuntu при ошибке Qt с сообщением про xcb проверьте наличие пакетов `libxcb-cursor0`, `libxkbcommon-x11-0`, `libgl1` и `libegl1`.

## Запуск из исходников

В виртуальном окружении Python 3.12 выполните команды из корня проекта.

```sh
python -m pip install -r requirements.txt
python Miniacro.py
```

Команда `python Miniacro.py --selftest` проверяет основные функции. Команда `python Miniacro.py --desktop-check` открывает окно, проверяет обработку временного PDF и экспорт в DOCX.

## Проверка скорости и графики

Запустите `python perf_gui.py`. Тест сам создаст два PDF по 120 страниц и 300 одностраничных файлов во временной папке. Он проверит перелистывание, масштаб, расположение печати, повороты, замазку, отмену и повтор правок. При пакетном сжатии он проверит каждый результат и сравнит исходники с их копиями в памяти.

Время указано в миллисекундах. `first_paint` измеряет время от открытия файла до перерисовки видимой области Qt. `forward` относится к новым страницам, `revisit` к повторным переходам, `zoom_repeat` к чередованию двух масштабов. `pulse` показывает интервалы между вызовами таймера с периодом 10 мс. По ним можно заметить паузы интерфейса. Эти замеры зависят от компьютера и не учитывают задержку монитора.

Для сохранения результатов в JSON и снимков окна используйте `python perf_gui.py --results result.json --capture screenshots`. В Linux без графической сессии можно запустить тест через `xvfb-run -a python perf_gui.py`.

## Сборка

В GitHub Actions откройте **MiniAcro Desktop → Run workflow** и выберите `main`. Для публикации отметьте **Publish tested archives on GitHub Releases**. Коммит в main с пометкой `[release] ` в начале сообщения также публикует выпуск при изменении программы, сборки или зависимостей. Обычные изменения этих файлов запускают только проверку и сборку.

Для локальной сборки на целевой системе установите `pyinstaller==6.22.3` в то же окружение и выполните `python build_desktop.py`. Для Linux без активного дисплея дополнительно нужны Xvfb и xauth.
