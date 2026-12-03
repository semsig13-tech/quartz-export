# TDOC Export

Экспорт выбранных Markdown-документов TDOC / Quartz v5 в DOCX и PDF в браузере.

## Возможности

- иерархический проводник с вложенными папками, раскрытием/сворачиванием и независимым выбором папок и документов;
- выбор всех документов или документов, видимых в дереве `.explorer`;
- генерация DOCX и PDF с внутренними переходами по выбранным документам и заголовкам;
- обработка Obsidian-ссылок `[[Документ]]`, `[[Документ#Раздел|текст]]` и вложений `![[изображение.png]]`;
- ссылки на невыбранные документы ведут на исходные страницы TDOC;
- изображения из `content/media` разрешаются через опубликованный каталог `media` и встраиваются в DOCX/PDF, если доступны браузеру;
- поддержка `configuration.baseUrl`, в том числе GitHub Pages в подкаталоге;
- настраиваемые CSS и XML-файл темы.

Экспорт выполняется на стороне браузера посетителя. Содержимое заметок не отправляется на внешний сервис.

## Подключение в TDOC

Добавьте запись в существующий массив `plugins` файла `quartz.config.yaml`:

```yaml
  - source: github:semsig13-tech/quartz-export#integration-test
    enabled: true
    order: 95
    options:
      manifestPath: static/tdoc-export-index.json
      iconPath: static/tdoc-export.svg
      toolbarSelector: ".search, .darkmode, .readermode"
      explorerSelector: ".explorer"
      buttonLabel: "Экспорт"
      customCss: static/export.css
      themeXml: themes/export-theme.xml
      includeDrafts: false
```

TDOC устанавливает Git-плагины собственным загрузчиком. Локальная сборка:

```bash
npm ci
npx quartz plugin install
npx quartz build --serve
```

## Файлы

- `src/index.ts` — Quartz emitter, manifest и подключение browser client;
- `src/client.ts` — окно выбора и генераторы DOCX/PDF;
- `src/types.ts` — типы параметров и manifest;
- `static/icon.svg` — иконка;
- `static/export.css` — стили интерфейса;
- `themes/export-theme.xml` — базовая тема экспорта.

## Ограничения

Это интеграционная версия для проверки в отдельной ветке TDOC, а не production-релиз. Поддерживаются стандартные Markdown-ссылки и основные Obsidian wiki-ссылки на документы и заголовки. Сложные Obsidian/Quartz-конструкции (блоковые ссылки, трансклюзии произвольных страниц и интерактивные компоненты) могут потребовать дополнительной обработки. Изображения загружаются браузером с опубликованного сайта; внешние источники должны разрешать CORS. PDF остаётся растровым по содержимому страницы, но для ссылок добавляются PDF-аннотации переходов. XML-файл задаёт ограниченный набор параметров темы, а не произвольные правила оформления.
