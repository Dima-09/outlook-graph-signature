# Outlook Graph Signature

Корпоративная надстройка BDO вставляет персональную HTML-подпись при создании письма в Outlook. Данные сотрудника поступают из Microsoft Graph. Панель **Sign in** в настольном интерфейсе позволяет выполнить интерактивный вход и проверить полученный профиль.

Исходники и история разработки находятся в [GitHub](https://github.com/Dima-09/outlook-graph-signature). DEV и PROD собираются из общей ветки `main`. Владелец публикует выбранную среду из текущего локального рабочего дерева в её Cloudflare Worker.

## Быстрый старт

Для локальной работы нужны Git, Node.js 22.12 или новее и npm. Выполните из каталога разработки:

```sh
git clone https://github.com/Dima-09/outlook-graph-signature.git
cd outlook-graph-signature
npm ci
npm test
npm run build:all
```

В PowerShell при блокировке `npm.ps1` используйте `npm.cmd`. Команда `npm ci` устанавливает в том числе локальный Wrangler.

| Команда | Результат |
| --- | --- |
| `npm test` | Локальные тесты сборки, подписи и выпуска с подставными ответами Cloudflare |
| `npm run build:dev` / `npm run build:prod` | Сборка выбранной среды в `dist/dev/` или `dist/prod/` |
| `npm run build:all` | Обе локальные сборки в порядке DEV → PROD |
| `npm run deploy:dev` / `npm run deploy:prod` | Новая сборка, публикация выбранной среды и проверка публичных файлов |
| `npm run deploy:all` | Подготовка обеих сред, затем публикация и проверка сначала DEV, затем PROD |

Первый выпуск начните с DEV. Предупреждение `NOT CONFIGURED — DO NOT DEPLOY` допускает локальную сборку и блокирует выпуск. Порядок заполнения Account ID, авторизации и первой публикации приведён в [DEPLOYMENT.md](DEPLOYMENT.md).

## Документация

- [DEPLOYMENT.md](DEPLOYMENT.md) — подготовка инфраструктуры, выпуск, испытания в Outlook и откат.
- [ARCHITECTURE.md](ARCHITECTURE.md) — исходники, путь данных, контракт сборки и манифест.
- [AGENTS.md](AGENTS.md) — правила изменений и приёмки.
