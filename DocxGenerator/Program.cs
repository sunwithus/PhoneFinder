using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

// Создаём тестовый DOCX файл с телефонными номерами
var outputPath = args.Length > 0 ? args[0] : @"D:\dotnet\PhoneFinder\test_phones.docx";

Console.WriteLine($"Создаём тестовый DOCX файл: {outputPath}");

using var wordDoc = WordprocessingDocument.Create(outputPath, WordprocessingDocumentType.Document);

// Добавляем основную часть
var mainPart = wordDoc.AddMainDocumentPart();
mainPart.Document = new Document();
var body = mainPart.Document.AppendChild(new Body());

// Добавляем заголовок
var titlePara = new Paragraph();
var titleRun = new Run();
titleRun.AppendChild(new Text("Тестовые телефонные номера"));
titleRun.AppendChild(new Break());
titleRun.AppendChild(new Text("Создано для PhoneFinder"));
titlePara.AppendChild(titleRun);
body.AppendChild(titlePara);

// Пустой параграф для разделения
body.AppendChild(new Paragraph());

// Добавляем параграфы с телефонными номерами
var phoneNumbers = new[]
{
    "Контактный номер: +7 (495) 123-45-67",
    "Мобильный: +7 916 555-33-22",
    "Офис: +7 (812) 987-65-43",
    "Факс: +7 495 111-22-33",
    "Дополнительно: 8 916 777 88 99",
    "Украина: +380 44 123 4567",
    "Узбекистан: +998 90 123 45 67",
    "Простой номер: 123-45-67 (не телефон)",
    "Ещё контакт: +7-916-555-33-22",
    "Казахстан: +7 701 234 5678"
};

foreach (var text in phoneNumbers)
{
    var para = new Paragraph();
    var run = new Run();
    run.AppendChild(new Text(text));
    para.AppendChild(run);
    body.AppendChild(para);
}

// Пустой параграф
body.AppendChild(new Paragraph());

// Добавляем таблицу с номерами
var tableTitle = new Paragraph();
var tableTitleRun = new Run();
tableTitleRun.AppendChild(new Text("Контакты в таблице:"));
tableTitle.AppendChild(tableTitleRun);
body.AppendChild(tableTitle);

var table = new Table();

// Заголовок таблицы
var headerRow = new TableRow();
var headerCell1 = new TableCell(new Paragraph(new Run(new Text("Имя"))));
var headerCell2 = new TableCell(new Paragraph(new Run(new Text("Телефон"))));
headerRow.Append(headerCell1, headerCell2);
table.AppendChild(headerRow);

// Строки данных
var data = new[]
{
    new[] { "Иванов Иван", "+7 (916) 222-33-44" },
    new[] { "Петров Петр", "+7 495 333-44-55" },
    new[] { "Сидорова Анна", "8 916 444 55 66" },
    new[] { "Козлов Сергей", "+7-812-555-66-77" },
    new[] { "Новикова Мария", "+7 903 666 77 88" }
};

foreach (var row in data)
{
    var tableRow = new TableRow();
    var cell1 = new TableCell(new Paragraph(new Run(new Text(row[0]))));
    var cell2 = new TableCell(new Paragraph(new Run(new Text(row[1]))));
    tableRow.Append(cell1, cell2);
    table.AppendChild(tableRow);
}

body.AppendChild(table);

mainPart.Document.Save();

Console.WriteLine($"✅ Создан тестовый файл: {outputPath}");
Console.WriteLine($"Содержит:");
Console.WriteLine($"  - {phoneNumbers.Length} номеров в параграфах");
Console.WriteLine($"  - {data.Length} номеров в таблице");
Console.WriteLine($"  - Итого: {phoneNumbers.Length + data.Length} номеров");
