# Ведомость в Excel для сайта GSE Models (Apps Script)

В редакторе Apps Script добавьте три файла (имена — без расширения в редакторе):

| Файл здесь        | В Apps Script           | Тип    |
|-------------------|-------------------------|--------|
| Vedomost.gs       | Vedomost                | Скрипт |
| VedomostJs.html   | VedomostJs              | HTML   |
| VedomostUi.html   | VedomostUi              | HTML   |

В `Index.html` две вставки:

1. Кнопка — в карточке с выбором группы, после кнопки «Список seed для печати»:

```html
<button class="sec" onclick="vedOpen()">Ведомость в Excel</button>
```

2. Подключение — в самом конце, перед `</body></html>`:

```html
<?!= HtmlService.createHtmlOutputFromFile('VedomostJs').getContent() ?>
<?!= HtmlService.createHtmlOutputFromFile('VedomostUi').getContent() ?>
```

Затем «Развернуть → Управление развёртываниями → Изменить → Новая версия».

Процент студента — итог из журнала (`_grandTotal` с весами группы), в ведомости он округляется до целого.
Перед скачиванием проценты можно поправить; пустое поле — «н/а».
