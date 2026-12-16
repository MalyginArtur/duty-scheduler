# Guard_duty — график дежурств

Составляет график дежурств на календарный месяц с максимальной
равномерностью (в целом и по категориям: четверги, пятницы, субботы,
воскресенья, будни) и экспортирует его в Excel для печати.

## Запуск из исходников

    python3 -m venv venv
    source venv/bin/activate
    pip install openpyxl pyinstaller
    python app.py

## Сборка в один файл

    Linux:   ./build.sh        -> dist/DutyScheduler
    Windows: build.bat         -> dist/DutyScheduler.exe

## Файлы

    app.py      — весь код программы
    build.sh    — сборка под Linux
    build.bat   — сборка под Windows
