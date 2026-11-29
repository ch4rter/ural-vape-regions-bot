# Архив функций от 29 ноября 2026

Исходная версия: `9e8c791131622b6d7ae76830250d768dc92bfcb8`.
Git-тег: `archive/before-feature-retirement-2026-11-29`.

Из рабочей версии удалены следующие пункты согласованного списка:

| Номера | Функции | Основные исходники в архиве |
| --- | --- | --- |
| 5, 7 | Поиск по прайсу, подборки и их Excel | bot.py, prices_db.py |
| 9, 10 | Inline-остатки и цены | inventory_inline.py, price_inline.py |
| 11, 12 | Inline-карточки заказов и печатные документы | order_inline.py, order_document_inline.py, assets/ |
| 14 | Ожидания /wait | bot.py, materials_db.py |
| 21 | Виджет /progress2 | progress_widget.py, progress_widget.html, bot.py |
| 22, 23 | Создание и реестр договоров | contracts.py, templates/, bot.py |
| 24–29 | CRM: клиенты, заметки, статусы, задачи, обзвон, итоги дня | crm_bot.py, crm_db.py, google_crm.py |
| 40 | Управление группировкой inline-товаров | inventory_grouping.py, bot.py |
| 44, 45 | /game и /memory | bot.py, materials_db.py |

Связанные тесты, зависимости, шаблоны и изображения есть в исходной версии.
Обычный /progress, полные прайсы, изменения прайса, материалы, регионы,
анкеты, роли, рассылки, отчёты, распределение Excel-заказа и уведомления
о статусах заказов сохранены.

## Независимая резервная копия

На ПК: `C:\Users\Mi\Desktop\Закодированный\UralVapeBot-backups\2026-11-29-before-feature-retirement`.
Внутри: `source.zip` (исходники), `source-history.bundle` (Git-история),
`manifest.json` (SHA256 и исходный коммит). Содержимое ZIP сверено с Git,
bundle проверен командой `git bundle verify`. Секреты и рабочие данные
в эти архивы исходников не включены.

Снимок рабочих данных сервера перед изменением:
`/opt/ural-vape-regions-bot/backups/2026-11-29-feature-retirement`.
SQLite скопированы через SQLite backup API и проверены integrity_check.
Существующие данные ожиданий, памяти, CRM, договоров и группировок
не удаляются. Штатный ZIP-бэкап продолжает включать CRM и договоры.

## Восстановление выбранной функции

Не откатывать весь рабочий бот и не заменять рабочие базы старым снимком.
Создать отдельную папку для просмотра исходников (из папки проекта):

```powershell
git worktree add --detach ../UralVapeBot-archive-review archive/before-feature-retirement-2026-11-29
```

Если основной репозиторий недоступен, восстановить отдельную копию из bundle:

```powershell
git clone "C:\Users\Mi\Desktop\Закодированный\UralVapeBot-backups\2026-11-29-before-feature-retirement\source-history.bundle" ../UralVapeBot-archive-review
```

Перенести нужный модуль, его обработчики, проверки ролей, зависимости,
ресурсы и тесты в актуальный код. Проверить совместимость сохранённых данных
и текущего Telegram API, выполнить тесты, затем отдельно развернуть.
Наличие кода в архиве не означает, что старый API останется совместимым навсегда.
