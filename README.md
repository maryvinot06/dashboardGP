# Good Point — визуальная статистика

Отчёт опубликован через GitHub Pages из папки `docs/` и защищён паролем:
`docs/index.html` содержит только зашифрованный отчёт (AES-256-GCM, ключ из пароля через PBKDF2,
600 000 итераций). Расшифровка идёт в браузере после ввода пароля.

Открытые данные (`report/data.json`, `report/goodpoint_*.html`) и Excel-файлы в репозиторий
не попадают — см. `.gitignore`. Репозиторий публичный.

## Добавить новый месяц

Помесячные данные хранятся зашифрованными в `data/months.enc` (тем же паролем), поэтому
старые Excel-файлы для пересборки не нужны.

```bash
export GP_PASSWORD='пароль'
python3 scripts/compute.py 2026-12 специалисты.xlsx стажёры.xlsx новые_контакты.xlsx > month.json
# если стажёров в месяце не было, вместо файла стажёров укажите -
python3 scripts/store.py add month.json
python3 scripts/store.py export > all.json
python3 scripts/build.py all.json report.html
python3 scripts/encrypt.py report.html docs/index.html
```

`report.html`, `all.json` и `month.json` не коммитить — это открытые данные.
