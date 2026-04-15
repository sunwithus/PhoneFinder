using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using PhoneFinder.Models;

namespace PhoneFinder.Services;

public class ExportService
{
    public async Task<byte[]> ExportToTxtAsync(List<PhoneNumberInfo> phoneNumbers)
    {
        var sb = new StringBuilder();
        // Шапка — табличные заголовки
        sb.AppendLine("№\tНомер (E.164)\tОригинал\tСтрана\tТип\tПовтор.\tУверенность\tВалидный");
        sb.AppendLine(new string('-', 100));

        for (int i = 0; i < phoneNumbers.Count; i++)
        {
            var p = phoneNumbers[i];
            sb.AppendLine($"{i + 1}\t{p.NormalizedNumber}\t{p.OriginalNumber}\t{p.CountryName}\t{p.TypeName}\t{p.OccurrenceCount}\t{p.ConfidencePercentage}%\t{(p.IsValid ? "Да" : "Нет")}");
        }

        return Encoding.UTF8.GetPreamble().Concat(Encoding.UTF8.GetBytes(sb.ToString())).ToArray();
    }

    public async Task<byte[]> ExportToXlsxAsync(List<PhoneNumberInfo> phoneNumbers)
    {
        using var memoryStream = new MemoryStream();

        using (var document = SpreadsheetDocument.Create(memoryStream, SpreadsheetDocumentType.Workbook))
        {
            // Workbook
            var workbookPart = document.AddWorkbookPart();
            workbookPart.Workbook = new Workbook();

            // WorksheetPart
            var worksheetPart = workbookPart.AddNewPart<WorksheetPart>();
            worksheetPart.Worksheet = new Worksheet();

            // SharedStringTable
            var sharedStringPart = workbookPart.AddNewPart<SharedStringTablePart>();
            sharedStringPart.SharedStringTable = new SharedStringTable();

            var headers = new[] { "№", "Номер (E.164)", "Оригинал", "Страна", "Тип", "Повтор.", "Уверенность", "Валидный" };

            // Добавляем строки в SharedStringTable
            var stringIndices = new List<uint>();
            foreach (var h in headers)
                stringIndices.Add(AddSharedString(sharedStringPart, h));

            foreach (var p in phoneNumbers)
            {
                stringIndices.Add(AddSharedString(sharedStringPart, "")); // № — число
                stringIndices.Add(AddSharedString(sharedStringPart, p.NormalizedNumber));
                stringIndices.Add(AddSharedString(sharedStringPart, p.OriginalNumber));
                stringIndices.Add(AddSharedString(sharedStringPart, p.CountryName ?? ""));
                stringIndices.Add(AddSharedString(sharedStringPart, p.TypeName));
                stringIndices.Add(AddSharedString(sharedStringPart, p.OccurrenceCount.ToString()));
                stringIndices.Add(AddSharedString(sharedStringPart, p.ConfidencePercentage + "%"));
                stringIndices.Add(AddSharedString(sharedStringPart, p.IsValid ? "Да" : "Нет"));
            }

            sharedStringPart.SharedStringTable.Count = (uint)stringIndices.Count;

            // SheetData
            var sheetData = new SheetData();

            // Header row
            var headerRow = new Row { RowIndex = 1U, Height = 20D, CustomHeight = true };
            for (int col = 0; col < 8; col++)
            {
                var cell = new Cell
                {
                    CellValue = new CellValue(stringIndices[col].ToString()),
                    DataType = CellValues.SharedString,
                    CellReference = $"{(char)('A' + col)}1",
                    StyleIndex = 1 // жирный шрифт
                };
                headerRow.Append(cell);
            }
            sheetData.Append(headerRow);

            // Data rows
            for (int i = 0; i < phoneNumbers.Count; i++)
            {
                var row = new Row { RowIndex = (uint)(i + 2) };
                var baseIdx = 8 + i * 8;

                // Колонка A: номер строки (число)
                row.Append(new Cell
                {
                    CellValue = new CellValue((i + 1).ToString()),
                    DataType = CellValues.Number,
                    CellReference = $"A{i + 2}",
                    StyleIndex = 2
                });

                // Колонки B-H: shared strings (пропускаем index+0 — пустая строка для колонки A, которая не используется)
                var cols = new[] { 'B', 'C', 'D', 'E', 'F', 'G', 'H' };
                for (int c = 0; c < 7; c++)
                {
                    row.Append(new Cell
                    {
                        CellValue = new CellValue(stringIndices[baseIdx + c + 1].ToString()),
                        DataType = CellValues.SharedString,
                        CellReference = $"{cols[c]}{i + 2}",
                        StyleIndex = 2
                    });
                }

                sheetData.Append(row);
            }

            worksheetPart.Worksheet.Append(sheetData);

            // Column widths
            var colsPart = new Columns();
            var widths = new[] { 6u, 20u, 22u, 24u, 24u, 10u, 14u, 12u };
            for (uint i = 0; i < 8; i++)
            {
                colsPart.Append(new Column { Min = i + 1, Max = i + 1, Width = widths[i], CustomWidth = true });
            }
            worksheetPart.Worksheet.InsertAt(colsPart, 0);

            // Styles
            var workbookStyles = GenerateStylesheet();
            var stylesPart = workbookPart.AddNewPart<WorkbookStylesPart>();
            stylesPart.Stylesheet = workbookStyles;
            stylesPart.Stylesheet.Save();

            // Sheet
            var sheets = workbookPart.Workbook.AppendChild(new Sheets());
            sheets.Append(new Sheet { Id = workbookPart.GetIdOfPart(worksheetPart), SheetId = 1, Name = "Phone Numbers" });

            workbookPart.Workbook.Save();
        }

        return memoryStream.ToArray();
    }

    private static uint AddSharedString(SharedStringTablePart sst, string text)
    {
        var index = (uint)sst.SharedStringTable.ChildElements.Count;
        sst.SharedStringTable.AppendChild(new SharedStringItem(new Text(System.Security.SecurityElement.Escape(text))));
        return index;
    }

    private static Stylesheet GenerateStylesheet()
    {
        var stylesheet = new Stylesheet();

        // Fonts: 0=обычный, 1=жирный
        var fonts = new Fonts(
            new Font(new FontSize { Val = 11 }, new FontName { Val = "Calibri" }),
            new Font(new Bold(), new FontSize { Val = 11 }, new FontName { Val = "Calibri" })
        ) { Count = 2 };

        // Fills: 0=none, 1=gray125, 2=голубой фон для шапки
        var fills = new Fills(
            new Fill(new PatternFill { PatternType = PatternValues.None }),
            new Fill(new PatternFill { PatternType = PatternValues.Gray125 }),
            new Fill(new PatternFill
            {
                PatternType = PatternValues.Solid,
                ForegroundColor = new ForegroundColor { Rgb = "FFD6E4F0" },
                BackgroundColor = new BackgroundColor { Indexed = 64 }
            })
        ) { Count = 3 };

        // Borders: один пустой
        var borders = new Borders(new Border()) { Count = 1 };

        // CellStyleXfs
        var cellStyleXfs = new CellStyleFormats(new CellFormat
        {
            NumberFormatId = 0, FontId = 0, FillId = 0, BorderId = 0
        }) { Count = 1 };

        // CellXfs: 0=обычный, 1=жирный+фон (шапка), 2=обычный для данных
        var cellXfs = new CellFormats(
            new CellFormat { NumberFormatId = 0, FontId = 0, FillId = 0, BorderId = 0, FormatId = 0 },
            new CellFormat { NumberFormatId = 0, FontId = 1, FillId = 2, BorderId = 0, FormatId = 0, ApplyFont = true, ApplyFill = true },
            new CellFormat { NumberFormatId = 0, FontId = 0, FillId = 0, BorderId = 0, FormatId = 0 }
        ) { Count = 3 };

        // CellStyles
        var cellStyles = new CellStyles(new CellStyle { Name = "Normal", FormatId = 0, BuiltinId = 0 }) { Count = 1 };

        stylesheet.Append(fonts, fills, borders, cellStyleXfs, cellXfs, cellStyles);
        return stylesheet;
    }

    public async Task<byte[]> ExportToDocxAsync(List<PhoneNumberInfo> phoneNumbers)
    {
        using var memoryStream = new MemoryStream();

        var contentTypes = @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<Types xmlns=""http://schemas.openxmlformats.org/package/2006/content-types"">
  <Default Extension=""rels"" ContentType=""application/vnd.openxmlformats-package.relationships+xml""/>
  <Default Extension=""xml"" ContentType=""application/xml""/>
  <Override PartName=""/word/document.xml"" ContentType=""application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml""/>
</Types>";

        var docSb = new StringBuilder();
        docSb.AppendLine(@"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>");
        docSb.AppendLine(@"<w:document xmlns:w=""http://schemas.openxmlformats.org/wordprocessingml/2006/main"">");
        docSb.AppendLine(@"  <w:body>");

        // Заголовок
        docSb.AppendLine(@"    <w:p>");
        docSb.AppendLine(@"      <w:r>");
        docSb.AppendLine(@"        <w:rPr><w:b/><w:sz w:val=""32""/></w:rPr>");
        docSb.AppendLine(@"        <w:t>Извлечённые телефонные номера</w:t>");
        docSb.AppendLine(@"      </w:r>");
        docSb.AppendLine(@"    </w:p>");
        docSb.AppendLine(@"    <w:p/>");

        // Шапка таблицы
        docSb.AppendLine(@"    <w:p>");
        foreach (var header in new[] { "№", "Номер (E.164)", "Оригинал", "Страна", "Тип", "Повтор.", "Уверенность", "Валидный" })
        {
            docSb.AppendLine(@"      <w:r>");
            docSb.AppendLine(@"        <w:rPr><w:b/><w:sz w:val=""22""/></w:rPr>");
            docSb.AppendLine($"        <w:t>{System.Security.SecurityElement.Escape(header)}</w:t>");
            docSb.AppendLine(@"      </w:r>");
            docSb.AppendLine(@"      <w:r><w:t xml:space=""preserve"">   </w:t></w:r>");
        }
        docSb.AppendLine(@"    </w:p>");
        docSb.AppendLine(@"    <w:p>");
        docSb.AppendLine(@"      <w:r><w:t>");
        docSb.AppendLine(new string('-', 120));
        docSb.AppendLine(@"      </w:t></w:r>");
        docSb.AppendLine(@"    </w:p>");

        // Данные
        for (int i = 0; i < phoneNumbers.Count; i++)
        {
            var p = phoneNumbers[i];
            docSb.AppendLine(@"    <w:p>");

            void AddField(string value)
            {
                docSb.AppendLine(@"      <w:r>");
                docSb.AppendLine(@"        <w:rPr><w:sz w:val=""22""/></w:rPr>");
                docSb.AppendLine($"        <w:t>{System.Security.SecurityElement.Escape(value)}</w:t>");
                docSb.AppendLine(@"      </w:r>");
                docSb.AppendLine(@"      <w:r><w:t xml:space=""preserve"">   </w:t></w:r>");
            }

            AddField((i + 1).ToString());
            AddField(p.NormalizedNumber);
            AddField(p.OriginalNumber);
            AddField(p.CountryName ?? "");
            AddField(p.TypeName);
            AddField(p.OccurrenceCount.ToString());
            AddField(p.ConfidencePercentage + "%");
            AddField(p.IsValid ? "Да" : "Нет");

            docSb.AppendLine(@"    </w:p>");
        }

        docSb.AppendLine(@"  </w:body>");
        docSb.AppendLine(@"</w:document>");

        using (var archive = new System.IO.Compression.ZipArchive(memoryStream, System.IO.Compression.ZipArchiveMode.Create, true))
        {
            var ctEntry = archive.CreateEntry("[Content_Types].xml");
            using (var writer = new StreamWriter(ctEntry.Open()))
                await writer.WriteAsync(contentTypes);

            var relsEntry = archive.CreateEntry("_rels/.rels");
            using (var writer = new StreamWriter(relsEntry.Open()))
                await writer.WriteAsync(@"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships"">
  <Relationship Id=""rId1"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"" Target=""word/document.xml""/>
</Relationships>");

            var docEntry = archive.CreateEntry("word/document.xml");
            using (var writer = new StreamWriter(docEntry.Open()))
                await writer.WriteAsync(docSb.ToString());
        }

        return memoryStream.ToArray();
    }

    public async Task<byte[]> ExportToCsvAsync(List<PhoneNumberInfo> phoneNumbers)
    {
        var sb = new StringBuilder();
        sb.AppendLine("№;Номер (E.164);Оригинал;Страна;Тип;Повтор.;Уверенность;Валидный");

        for (int i = 0; i < phoneNumbers.Count; i++)
        {
            var p = phoneNumbers[i];
            sb.AppendLine($"{i + 1};{p.NormalizedNumber};{p.OriginalNumber};{p.CountryName};{p.TypeName};{p.OccurrenceCount};{p.ConfidencePercentage}%;{(p.IsValid ? "Да" : "Нет")}");
        }

        return Encoding.UTF8.GetPreamble().Concat(Encoding.UTF8.GetBytes(sb.ToString())).ToArray();
    }

    public async Task<byte[]> ExportToHtmlAsync(List<PhoneNumberInfo> phoneNumbers)
    {
        var sb = new StringBuilder();
        sb.AppendLine("<!DOCTYPE html>");
        sb.AppendLine("<html lang=\"ru\">");
        sb.AppendLine("<head>");
        sb.AppendLine("  <meta charset=\"utf-8\">");
        sb.AppendLine("  <meta name=\"viewport\" content=\"width=device-width, initial-scale=1.0\">");
        sb.AppendLine("  <title>PhoneFinder — Результаты</title>");
        sb.AppendLine("  <style>");
        sb.AppendLine("    * { margin: 0; padding: 0; box-sizing: border-box; }");
        sb.AppendLine("    body { font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; background: #f5f5f5; color: #333; padding: 20px; }");
        sb.AppendLine("    h1 { text-align: center; margin-bottom: 20px; font-size: 1.5rem; color: #1a73e8; }");
        sb.AppendLine("    .stats { display: flex; gap: 16px; justify-content: center; margin-bottom: 20px; flex-wrap: wrap; }");
        sb.AppendLine("    .stat-card { background: #fff; border-radius: 8px; padding: 16px 24px; text-align: center; box-shadow: 0 1px 3px rgba(0,0,0,0.1); }");
        sb.AppendLine("    .stat-value { font-size: 1.5rem; font-weight: 700; color: #1a73e8; }");
        sb.AppendLine("    .stat-label { font-size: 0.8rem; color: #666; margin-top: 4px; }");
        sb.AppendLine("    .table-container { overflow-x: auto; background: #fff; border-radius: 8px; box-shadow: 0 1px 3px rgba(0,0,0,0.1); }");
        sb.AppendLine("    table { width: 100%; border-collapse: collapse; }");
        sb.AppendLine("    th { background: #1a73e8; color: #fff; padding: 12px 10px; text-align: left; font-weight: 600; position: sticky; top: 0; }");
        sb.AppendLine("    td { padding: 10px; border-top: 1px solid #e0e0e0; }");
        sb.AppendLine("    tr:hover td { background: #f0f4ff; }");
        sb.AppendLine("    .phone-number { font-family: 'Consolas', monospace; font-weight: 600; color: #1a73e8; }");
        sb.AppendLine("    .confidence-bar { width: 60px; height: 8px; background: #e0e0e0; border-radius: 4px; overflow: hidden; display: inline-block; vertical-align: middle; margin-right: 6px; }");
        sb.AppendLine("    .confidence-fill { height: 100%; border-radius: 4px; }");
        sb.AppendLine("    .badge { display: inline-block; padding: 2px 8px; border-radius: 10px; font-size: 0.8rem; color: #fff; }");
        sb.AppendLine("    .badge-info { background: #4caf50; }");
        sb.AppendLine("    .badge-warning { background: #ff9800; }");
        sb.AppendLine("    .footer { text-align: center; margin-top: 20px; color: #999; font-size: 0.8rem; }");
        sb.AppendLine("  </style>");
        sb.AppendLine("</head>");
        sb.AppendLine("<body>");

        sb.AppendLine($"<h1>📞 PhoneFinder — Найдено {phoneNumbers.Count} номеров</h1>");

        // Статистика
        var ruKzCount = phoneNumbers.Count(p => p.CountryName?.Contains("Россия") == true || p.CountryName?.Contains("Казахстан") == true);
        var mobileCount = phoneNumbers.Count(p => p.Type == PhoneNumbers.PhoneNumberType.MOBILE);
        var totalCount = phoneNumbers.Sum(p => p.OccurrenceCount);

        sb.AppendLine("<div class=\"stats\">");
        sb.AppendLine($"  <div class=\"stat-card\"><div class=\"stat-value\">{phoneNumbers.Count}</div><div class=\"stat-label\">Уникальных</div></div>");
        sb.AppendLine($"  <div class=\"stat-card\"><div class=\"stat-value\">{totalCount}</div><div class=\"stat-label\">Всего</div></div>");
        sb.AppendLine($"  <div class=\"stat-card\"><div class=\"stat-value\">{ruKzCount}</div><div class=\"stat-label\">Россия/КЗ</div></div>");
        sb.AppendLine($"  <div class=\"stat-card\"><div class=\"stat-value\">{mobileCount}</div><div class=\"stat-label\">Мобильных</div></div>");
        sb.AppendLine("</div>");

        // Таблица
        sb.AppendLine("<div class=\"table-container\">");
        sb.AppendLine("<table>");
        sb.AppendLine("  <thead><tr>");
        sb.AppendLine("    <th>№</th><th>Номер (E.164)</th><th>Оригинал</th><th>Страна</th><th>Тип</th><th>Повтор.</th><th>Уверенность</th><th>Валидный</th>");
        sb.AppendLine("  </tr></thead>");
        sb.AppendLine("  <tbody>");

        for (int i = 0; i < phoneNumbers.Count; i++)
        {
            var p = phoneNumbers[i];
            var color = p.ConfidencePercentage > 50 ? "#4caf50" : p.ConfidencePercentage > 20 ? "#ff9800" : "#f44336";
            var badgeClass = p.OccurrenceCount > 2 ? "badge-warning" : "badge-info";

            sb.AppendLine("  <tr>");
            sb.AppendLine($"    <td>{i + 1}</td>");
            sb.AppendLine($"    <td class=\"phone-number\">{p.NormalizedNumber}</td>");
            sb.AppendLine($"    <td>{p.OriginalNumber}</td>");
            sb.AppendLine($"    <td>{p.CountryName}</td>");
            sb.AppendLine($"    <td>{p.TypeName}</td>");
            sb.AppendLine($"    <td><span class=\"badge {badgeClass}\">{p.OccurrenceCount}</span></td>");
            sb.AppendLine($"    <td><div class=\"confidence-bar\"><div class=\"confidence-fill\" style=\"width:{p.ConfidencePercentage}%;background:{color}\"></div></div>{p.ConfidencePercentage}%</td>");
            sb.AppendLine($"    <td>{(p.IsValid ? "Да" : "Нет")}</td>");
            sb.AppendLine("  </tr>");
        }

        sb.AppendLine("  </tbody>");
        sb.AppendLine("</table>");
        sb.AppendLine("</div>");

        sb.AppendLine($"<div class=\"footer\">PhoneFinder © {DateTime.Now.Year}</div>");
        sb.AppendLine("</body>");
        sb.AppendLine("</html>");

        return Encoding.UTF8.GetBytes(sb.ToString());
    }
}
