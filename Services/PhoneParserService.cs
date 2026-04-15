using System.Text;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using PhoneFinder.Models;
using PhoneNumbers;

namespace PhoneFinder.Services;

public partial class PhoneParserService
{
    private readonly PhoneNumberUtil _phoneUtil = PhoneNumberUtil.GetInstance();

    [GeneratedRegex(@"(?:\+?\d{1,3}[\s\-\.\(\)]?)?(?:\(\d{1,5}\)|\d{1,5})[\s\-\.\(\)]?\d{3,14}(?:[\s\-\.\(\)]?\d{3,14})*", RegexOptions.Compiled)]
    private static partial Regex PhoneRegex();

    private static readonly Regex _phoneRegex = PhoneRegex();

    private static readonly Dictionary<string, string> CountryCodeNames = new()
    {
        { "7", "Россия/Казахстан" },
        { "380", "Украина" },
        { "998", "Узбекистан" },
        { "1", "США/Канада" },
        { "44", "Великобритания" },
        { "49", "Германия" },
        { "33", "Франция" },
        { "86", "Китай" },
        { "91", "Индия" },
        { "81", "Япония" },
        { "82", "Южная Корея" },
        { "39", "Италия" },
        { "34", "Испания" },
        { "55", "Бразилия" },
        { "61", "Австралия" },
        { "90", "Турция" },
        { "48", "Польша" },
        { "996", "Кыргызстан" },
        { "992", "Таджикистан" },
        { "375", "Беларусь" },
        { "374", "Армения" },
        { "994", "Азербайджан" },
        { "995", "Грузия" },
        { "371", "Латвия" },
        { "370", "Литва" },
        { "372", "Эстония" },
        { "373", "Молдова" },
    };

    public async Task<List<PhoneNumberInfo>> ExtractPhoneNumbersFromFileAsync(Stream fileStream, string fileName)
    {
        var content = await ReadFileContentAsync(fileStream, fileName);
        Console.WriteLine($"[PhoneParser] Извлечённый текст ({content.Length} символов): {content}");
        return ExtractPhoneNumbersFromText(content);
    }

    public List<PhoneNumberInfo> ExtractPhoneNumbersFromText(string text)
    {
        var matches = _phoneRegex.Matches(text);
        Console.WriteLine($"[PhoneParser] Найдено совпадений regex: {matches.Count}");
        
        var phoneNumbers = new Dictionary<string, PhoneNumberInfo>();

        foreach (Match match in matches)
        {
            var rawNumber = match.Value.Trim();
            if (string.IsNullOrWhiteSpace(rawNumber) || rawNumber.Length < 5)
                continue;

            try
            {
                var phoneInfo = TryParsePhoneNumber(rawNumber);
                if (phoneInfo != null && phoneInfo.IsValid)
                {
                    if (phoneNumbers.ContainsKey(phoneInfo.NormalizedNumber))
                    {
                        phoneNumbers[phoneInfo.NormalizedNumber].OccurrenceCount++;
                    }
                    else
                    {
                        phoneNumbers[phoneInfo.NormalizedNumber] = phoneInfo;
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[PhoneParser] Ошибка парсинга '{rawNumber}': {ex.Message}");
            }
        }

        var totalNumbers = phoneNumbers.Values.Sum(p => p.OccurrenceCount);
        foreach (var phone in phoneNumbers.Values)
        {
            phone.ConfidencePercentage = totalNumbers > 0 
                ? (int)Math.Round((double)phone.OccurrenceCount / totalNumbers * 100) 
                : 100;
        }

        return phoneNumbers.Values
            .OrderByDescending(p => p.OccurrenceCount)
            .ToList();
    }

    private PhoneNumberInfo? TryParsePhoneNumber(string rawNumber)
    {
        var cleanedNumber = Regex.Replace(rawNumber, @"[\s\-\.\(\)]+", "");

        if (cleanedNumber.StartsWith("+"))
        {
            cleanedNumber = cleanedNumber.Substring(1);
        }

        // Если номер начинается с 8 для российских номеров, заменим на 7
        if (cleanedNumber.StartsWith("8") && cleanedNumber.Length == 11)
        {
            cleanedNumber = "7" + cleanedNumber.Substring(1);
        }

        string? detectedCountryCode = null;
        string? detectedCountryName = null;

        if (cleanedNumber.Length >= 3)
        {
            var code3 = cleanedNumber.Substring(0, 3);
            if (CountryCodeNames.ContainsKey(code3))
            {
                detectedCountryCode = code3;
                detectedCountryName = CountryCodeNames[code3];
            }
        }

        if (detectedCountryCode == null && cleanedNumber.Length >= 2)
        {
            var code2 = cleanedNumber.Substring(0, 2);
            if (CountryCodeNames.ContainsKey(code2))
            {
                detectedCountryCode = code2;
                detectedCountryName = CountryCodeNames[code2];
            }
        }

        if (detectedCountryCode == null && cleanedNumber.Length >= 1)
        {
            var code1 = cleanedNumber.Substring(0, 1);
            if (CountryCodeNames.ContainsKey(code1))
            {
                detectedCountryCode = code1;
                detectedCountryName = CountryCodeNames[code1];
            }
        }

        PhoneNumber? phoneNumber = null;
        string? finalCountryCode = null;
        string? finalCountryName = null;

        var codesToTry = new List<string>();
        if (detectedCountryCode != null)
            codesToTry.Add(detectedCountryCode);

        codesToTry.Add("7");
        codesToTry.Add("380");
        codesToTry.Add("998");
        codesToTry.Add("375");
        codesToTry.Add("1");

        foreach (var code in codesToTry.Distinct())
        {
            try
            {
                string numberToParse;
                if (cleanedNumber.StartsWith(code))
                {
                    numberToParse = "+" + cleanedNumber;
                }
                else
                {
                    numberToParse = "+" + code + cleanedNumber;
                }

                var parsed = _phoneUtil.Parse(numberToParse, null);
                if (_phoneUtil.IsValidNumber(parsed))
                {
                    phoneNumber = parsed;
                    var regionCode = _phoneUtil.GetRegionCodeForNumber(parsed);
                    finalCountryCode = parsed.CountryCode.ToString();

                    if (CountryCodeNames.ContainsKey(finalCountryCode))
                    {
                        finalCountryName = CountryCodeNames[finalCountryCode];
                    }
                    else if (!string.IsNullOrEmpty(regionCode))
                    {
                        try
                        {
                            var regionInfo = new System.Globalization.RegionInfo(regionCode);
                            finalCountryName = regionInfo.DisplayName;
                        }
                        catch
                        {
                            finalCountryName = regionCode;
                        }
                    }
                    else
                    {
                        finalCountryName = $"Код: +{finalCountryCode}";
                    }

                    break;
                }
            }
            catch
            {
                // Продолжаем с другим кодом
            }
        }

        if (phoneNumber == null || !_phoneUtil.IsValidNumber(phoneNumber))
        {
            return null;
        }

        var normalizedNumber = _phoneUtil.Format(phoneNumber, PhoneNumberFormat.E164);

        return new PhoneNumberInfo
        {
            OriginalNumber = rawNumber,
            NormalizedNumber = normalizedNumber,
            CountryCode = finalCountryCode,
            CountryName = finalCountryName,
            Type = _phoneUtil.GetNumberType(phoneNumber),
            IsValid = true,
            ConfidencePercentage = 0
        };
    }

    private async Task<string> ReadFileContentAsync(Stream fileStream, string fileName)
    {
        var extension = Path.GetExtension(fileName).ToLowerInvariant();

        switch (extension)
        {
            case ".txt":
                using (var reader = new StreamReader(fileStream, Encoding.UTF8, detectEncodingFromByteOrderMarks: true))
                {
                    return await reader.ReadToEndAsync();
                }

            case ".docx":
                return await ReadDocxContentAsync(fileStream);

            case ".xlsx":
                return await ReadXlsxContentAsync(fileStream);

            default:
                using (var reader = new StreamReader(fileStream, Encoding.UTF8))
                {
                    return await reader.ReadToEndAsync();
                }
        }
    }

    private async Task<string> ReadDocxContentAsync(Stream fileStream)
    {
        try
        {
            Console.WriteLine("[PhoneParser] Чтение DOCX через DocumentFormat.OpenXml...");
            fileStream.Position = 0;

            using var wordDoc = WordprocessingDocument.Open(fileStream, false);
            var body = wordDoc.MainDocumentPart?.Document?.Body;
            if (body == null)
            {
                Console.WriteLine("[PhoneParser] DOCX: Body не найден");
                return string.Empty;
            }

            var sb = new StringBuilder();
            
            // Извлекаем текст из всех параграфов
            foreach (var para in body.Elements<DocumentFormat.OpenXml.Wordprocessing.Paragraph>())
            {
                var text = para.InnerText;
                if (!string.IsNullOrWhiteSpace(text))
                {
                    sb.AppendLine(text);
                }
            }
            
            // Также извлекаем текст из таблиц (если есть)
            foreach (var table in body.Elements<DocumentFormat.OpenXml.Wordprocessing.Table>())
            {
                foreach (var row in table.Elements<DocumentFormat.OpenXml.Wordprocessing.TableRow>())
                {
                    foreach (var cell in row.Elements<DocumentFormat.OpenXml.Wordprocessing.TableCell>())
                    {
                        foreach (var para in cell.Elements<DocumentFormat.OpenXml.Wordprocessing.Paragraph>())
                        {
                            var text = para.InnerText;
                            if (!string.IsNullOrWhiteSpace(text))
                            {
                                sb.AppendLine(text);
                            }
                        }
                    }
                }
            }

            var result = sb.ToString();
            Console.WriteLine($"[PhoneParser] DOCX прочитан: {result.Length} символов");
            
            // Выводим первые 500 символов для отладки
            if (result.Length > 0)
            {
                var preview = result.Length > 500 ? result.Substring(0, 500) : result;
                Console.WriteLine($"[PhoneParser] DOCX превью: {preview}");
            }
            
            return result;
        }
        catch (Exception ex)
        {
            Console.WriteLine($"[PhoneParser] Ошибка чтения DOCX: {ex.Message}");
            Console.WriteLine($"[PhoneParser] StackTrace: {ex.StackTrace}");
            return string.Empty;
        }
    }

    private async Task<string> ReadXlsxContentAsync(Stream fileStream)
    {
        try
        {
            Console.WriteLine("[PhoneParser] Чтение XLSX через DocumentFormat.OpenXml...");
            fileStream.Position = 0;
            
            using var spreadsheetDoc = SpreadsheetDocument.Open(fileStream, false);
            var workbookPart = spreadsheetDoc.WorkbookPart;
            if (workbookPart == null)
            {
                Console.WriteLine("[PhoneParser] XLSX: WorkbookPart не найден");
                return string.Empty;
            }

            var sb = new StringBuilder();
            var sharedStringTable = workbookPart.SharedStringTablePart;
            var sharedStrings = sharedStringTable?.SharedStringTable?.Elements<SharedStringItem>().ToArray();

            foreach (var sheet in workbookPart.Workbook.Sheets?.Elements<Sheet>() ?? Enumerable.Empty<Sheet>())
            {
                var worksheetPart = (WorksheetPart)workbookPart.GetPartById(sheet.Id!);
                var sheetData = worksheetPart.Worksheet.Elements<SheetData>().FirstOrDefault();
                if (sheetData == null) continue;

                foreach (var row in sheetData.Elements<Row>())
                {
                    foreach (var cell in row.Elements<Cell>())
                    {
                        var value = GetCellValue(cell, sharedStrings);
                        if (!string.IsNullOrWhiteSpace(value))
                        {
                            sb.Append(value + " ");
                        }
                    }
                    sb.AppendLine();
                }
            }

            var result = sb.ToString();
            Console.WriteLine($"[PhoneParser] XLSX прочитан: {result.Length} символов");
            return result;
        }
        catch (Exception ex)
        {
            Console.WriteLine($"[PhoneParser] Ошибка чтения XLSX: {ex.Message}");
            return string.Empty;
        }
    }

    private static string GetCellValue(Cell cell, IEnumerable<SharedStringItem>? sharedStrings)
    {
        if (cell.CellValue == null) return string.Empty;

        var value = cell.CellValue.Text;

        if (cell.DataType?.Value == CellValues.SharedString && sharedStrings != null)
        {
            if (int.TryParse(value, out var index) && index >= 0 && index < sharedStrings.Count())
            {
                var sharedString = sharedStrings.ElementAt(index);
                return sharedString.InnerText;
            }
        }

        return value;
    }

    // Метод для чтения файла с сервера (для тестирования)
    public async Task<List<PhoneNumberInfo>> ExtractFromServerFileAsync(string filePath)
    {
        Console.WriteLine($"[PhoneParser] Чтение файла с сервера: {filePath}");
        
        if (!File.Exists(filePath))
        {
            Console.WriteLine($"[PhoneParser] Файл не существует: {filePath}");
            return new List<PhoneNumberInfo>();
        }

        using var fileStream = File.OpenRead(filePath);
        var fileName = Path.GetFileName(filePath);
        return await ExtractPhoneNumbersFromFileAsync(fileStream, fileName);
    }
}
