# PPTX Importer — Figma Plugin

Плагин для импорта `.pptx` файлов прямо в Figma. Каждый слайд становится отдельным фреймом.

## Что умеет

- ✅ Импорт текста (с сохранением размера, цвета, жирности, курсива)
- ✅ Импорт изображений (PNG, JPG, GIF, WebP)
- ✅ Импорт прямоугольных фигур с заливкой
- ✅ Корректные размеры и позиции элементов
- ✅ Прогресс-индикатор

## Структура проекта

```
figma-pptx-importer/
├── manifest.json          # Конфиг плагина для Figma
├── package.json
├── tsconfig.json
├── webpack.config.js
└── src/
    ├── types.ts           # Общие типы
    ├── parser.ts          # Парсинг PPTX → SlideData[]
    ├── ui.ts              # Логика интерфейса
    ├── ui.html            # Разметка интерфейса
    └── code.ts            # Figma API: создание фреймов
```

## Установка и разработка

```bash
# Установить зависимости
npm install

# Сборка (watch режим для разработки)
npm run watch

# Продакшн сборка
npm run build
```

## Подключение в Figma

1. Запустить `npm run watch`
2. В Figma: `Plugins → Development → Import plugin from manifest...`
3. Выбрать файл `manifest.json` из папки проекта
4. Плагин появится в `Plugins → Development`

## Как работает

### Парсинг (parser.ts)
PPTX — это ZIP-архив с XML-файлами внутри:
- `ppt/slides/slide1.xml` — содержимое каждого слайда
- `ppt/slides/_rels/slide1.xml.rels` — ссылки на медиафайлы
- `ppt/presentation.xml` — размеры слайдов

Используется **JSZip** для распаковки и **DOMParser** для разбора XML.

### Рендеринг (code.ts)
Для каждого слайда создаётся `Frame`, внутрь добавляются:
- `Text` — для текстовых элементов
- `Rectangle` с image fill — для изображений
- `Rectangle` — для фигур

## Что можно улучшить

- [ ] Поддержка градиентов
- [ ] Импорт таблиц
- [ ] Сохранение шрифтов из PPTX
- [ ] Поддержка фона слайда
- [ ] Группировки элементов
- [ ] Поддержка SmartArt
