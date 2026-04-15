using PhoneNumbers;

namespace PhoneFinder.Models;

public class PhoneNumberInfo
{
    public string OriginalNumber { get; set; } = string.Empty;
    public string NormalizedNumber { get; set; } = string.Empty;
    public string? CountryCode { get; set; }
    public string? CountryName { get; set; }
    public PhoneNumberType Type { get; set; }
    public string TypeName => Type switch
    {
        PhoneNumberType.FIXED_LINE => "Городской",
        PhoneNumberType.MOBILE => "Мобильный",
        PhoneNumberType.FIXED_LINE_OR_MOBILE => "Городской или мобильный",
        PhoneNumberType.TOLL_FREE => "Бесплатный звонок",
        PhoneNumberType.PREMIUM_RATE => "Платный номер",
        PhoneNumberType.SHARED_COST => "Разделённая стоимость",
        PhoneNumberType.VOIP => "VoIP",
        PhoneNumberType.PERSONAL_NUMBER => "Персональный номер",
        PhoneNumberType.PAGER => "Пейджер",
        PhoneNumberType.UAN => "UAN (универсальный доступ)",
        PhoneNumberType.VOICEMAIL => "Голосовая почта",
        PhoneNumberType.UNKNOWN => "Неизвестный тип",
        _ => "Неизвестный тип"
    };
    public bool IsValid { get; set; }
    public int ConfidencePercentage { get; set; }
    public int OccurrenceCount { get; set; } = 1;
}
