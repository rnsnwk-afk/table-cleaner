<a id="top"></a>

<p align="center">
  <a href="https://rnsnwk-afk.github.io/table-cleaner/"><picture><source media="(max-width: 576px) and (prefers-color-scheme: light)" srcset="docs/look/compact-light.svg"><source media="(max-width: 576px)" srcset="docs/look/compact.svg"><source media="(prefers-color-scheme: light)" srcset="docs/look/cover-light.svg"><img src="docs/look/cover.svg" alt="Чистые таблицы. Excel и CSV без повторов" width="100%"></picture></a>
</p>

<p align="center">
  <a href="#start"><img src="docs/look/open.svg" alt="Установка" height="42"></a> &nbsp;
  <a href="#usage"><img src="docs/look/start.svg" alt="Примеры" height="42"></a> &nbsp;
  <a href="#more"><img src="docs/look/all.svg" alt="Другие скрипты" height="42"></a>
</p>

<p align="center">
  <strong>Собирает несколько таблиц Excel и CSV в одну: без повторов, с телефонами, датами и суммами в одном виде.</strong>
</p>

<p align="center">
  <a href="https://github.com/rnsnwk-afk/table-cleaner/actions/workflows/tests.yml"><img src="https://github.com/rnsnwk-afk/table-cleaner/actions/workflows/tests.yml/badge.svg" alt="Тесты"></a>
  <img src="https://img.shields.io/badge/Python-3776AB?logo=python&amp;logoColor=white" alt="Python">
  <img src="https://img.shields.io/badge/openpyxl-168457" alt="openpyxl">
  <a href="LICENSE"><img src="https://img.shields.io/badge/license-MIT-lightgrey" alt="MIT"></a>
</p>

<p align="center">
  <picture><source media="(prefers-color-scheme: light)" srcset="docs/look/flow-light.svg"><img src="docs/look/flow.svg" alt="Собери таблицы · Убери повторы · Проверь итог" width="100%"></picture>
</p>

<a id="demo"></a>

<p align="center">
  <img width="100%" src="docs/screen.webp" alt="Две разные таблицы сверху и одна общая снизу">
</p>

## <a><img src="docs/look/star.svg" width="34" alt="" align="absmiddle"></a>&nbsp; Что умеет

- **Разные названия колонок** сводятся к одному: «ФИО», «Клиент» и «Имя» станут одной колонкой.
- **Телефоны, почта, даты и суммы** приводятся к общему виду.
- **Повторы** находятся по телефону или почте, а пустые поля дополняются из повтора.
- **Ничего не пропадает молча.** Спорные значения попадают на лист «Проверить», убранные повторы на лист «Повторы», с файлом и номером строки.
- **Свои колонки** описываются в файле, например товары по артикулу.
- **Безопасно для Excel:** текст вида `=1+1` не превращается в формулу.

<a id="start"></a>

## <a><img src="docs/look/terminal.svg" width="34" alt="" align="absmiddle"></a>&nbsp; Установка

<p align="center">
  <picture><source media="(prefers-color-scheme: light)" srcset="docs/look/terminal-light.svg"><img src="docs/look/terminal.svg" alt="Как склонировать репозиторий" width="100%"></picture>
</p>

Нужен Python 3.12 или новее.

```bash
git clone https://github.com/rnsnwk-afk/table-cleaner
cd table-cleaner
pip install -r requirements.txt
```

<a id="usage"></a>

## <a><img src="docs/look/keys.svg" width="34" alt="" align="absmiddle"></a>&nbsp; Как пользоваться

```bash
python tableclean.py заявки.csv магазин.xlsx -o итог.xlsx
python tableclean.py папка-с-таблицами
python tableclean.py прайс.xlsx --columns columns.example.toml
```

Попробовать на примере: `python tableclean.py example`.

Номера из десяти цифр без кода страны считаются номерами Казахстана или России. Старый формат `.xls` нужно сначала сохранить как `.xlsx`.

## <a><img src="docs/look/check.svg" width="34" alt="" align="absmiddle"></a>&nbsp; Тесты

```bash
python -m unittest discover -s tests
```

Лицензия MIT.

<p align="center">
  <img src="docs/look/line.svg" alt="" width="100%">
</p>

<details>

<summary><strong>Статистика проекта</strong></summary>

<p align="center">
  <a href="https://github.com/rnsnwk-afk/table-cleaner/commits/main"><img src="https://img.shields.io/github/last-commit/rnsnwk-afk/table-cleaner?style=flat&amp;color=60b86a" alt="Последний коммит"></a>
  <a href="https://github.com/rnsnwk-afk/table-cleaner/stargazers"><img src="https://img.shields.io/github/stars/rnsnwk-afk/table-cleaner?style=flat&amp;color=60b86a" alt="Звёзды"></a>
  <a href="https://github.com/rnsnwk-afk/table-cleaner/forks"><img src="https://img.shields.io/github/forks/rnsnwk-afk/table-cleaner?style=flat&amp;color=60b86a" alt="Форки"></a>
  <a href="https://github.com/rnsnwk-afk/table-cleaner/issues"><img src="https://img.shields.io/github/issues/rnsnwk-afk/table-cleaner?style=flat&amp;color=60b86a" alt="Открытые задачи"></a>
  <a href="https://github.com/rnsnwk-afk/table-cleaner/"><img src="https://img.shields.io/github/repo-size/rnsnwk-afk/table-cleaner?style=flat&amp;color=60b86a" alt="Размер репозитория"></a>
</p>

<p align="center">
  <a href="https://github.com/rnsnwk-afk/table-cleaner/graphs/contributors"><picture><source media="(prefers-color-scheme: light)" srcset="docs/showcase/chart-light.svg"><img src="docs/showcase/chart.svg" alt="Языки и коммиты проекта" width="100%"></picture></a>
</p>

<p align="center">
  <a href="https://github.com/rnsnwk-afk/table-cleaner/commits/main/"><picture><source media="(prefers-color-scheme: light)" srcset="docs/showcase/events-light.svg"><img src="docs/showcase/events.svg" alt="Коммиты за 30 дней" width="100%"></picture></a>
</p>

<p align="center">
  <a href="https://github.com/rnsnwk-afk/table-cleaner/commits/main/"><picture><source media="(prefers-color-scheme: light)" srcset="docs/showcase/grid-light.svg"><img src="docs/showcase/grid.svg" alt="Календарь коммитов" width="100%"></picture></a>
</p>

<p align="center">
  <sub>Графики на 23.12.2026 · <a href="docs/showcase/">Галерея оформления</a></sub>
</p>

</details>

<a id="more"></a>

<h3 align="center">Другие скрипты</h3>

<p align="center">
  <a href="https://github.com/rnsnwk-afk/bank-report"><img src="docs/look/tile-bank-report.svg" alt="Отчёт по выписке" width="114"></a>
  <a href="https://github.com/rnsnwk-afk/photo-batch"><img src="docs/look/tile-photo-batch.svg" alt="Фото пачкой" width="114"></a>
  <a href="https://github.com/rnsnwk-afk/invoice-maker"><img src="docs/look/tile-invoice-maker.svg" alt="Счета и акты" width="114"></a>
  <a href="https://github.com/rnsnwk-afk/backup-keeper"><img src="docs/look/tile-backup-keeper.svg" alt="Резервные копии" width="114"></a>
  <a href="https://github.com/rnsnwk-afk/site-checker"><img src="docs/look/tile-site-checker.svg" alt="Проверка сайта" width="114"></a>
  <a href="https://github.com/rnsnwk-afk/price-watch"><img src="docs/look/tile-price-watch.svg" alt="Слежение за ценами" width="114"></a>
  <a href="https://github.com/rnsnwk-afk/file-tidy"><img src="docs/look/tile-file-tidy.svg" alt="Порядок в папке" width="114"></a>
</p>

<p align="center">
  <a href="https://rnsnwk-afk.github.io/table-cleaner/">Страница проекта</a> &nbsp;·&nbsp; <a href="https://rnsnwk-afk.github.io/rnsnwk-afk/?category=scripts#catalog">Скрипты</a> &nbsp;·&nbsp; <a href="https://github.com/rnsnwk-afk/table-cleaner/discussions">Обсуждения</a> &nbsp;·&nbsp; <a href="https://github.com/rnsnwk-afk/table-cleaner/releases/tag/showcase-2026.12">Скачать оформление</a>
</p>

<p align="center">
  <a href="https://github.com/rnsnwk-afk">Все проекты</a> · <a href="https://github.com/rnsnwk-afk/table-cleaner/issues">Сообщить об ошибке</a> · <a href="LICENSE">MIT</a>
</p>

<p align="center">
  <a href="#top"><picture><source media="(prefers-color-scheme: light)" srcset="docs/look/footer-light.svg"><img src="docs/look/footer.svg" alt="Наверх" width="100%"></picture></a>
</p>
