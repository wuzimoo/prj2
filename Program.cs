using System.Globalization;
using UtilityExcelMacDemo;

var tariffs = new List<Tariff>
{
    new("Електроенергія", "кВт·год", 0.28),
    new("Вода", "м³", 1.50),
    new("Газ", "м³", 0.90),
};

Console.WriteLine("=== Комунальні послуги (XLSX, без COM, працює на macOS) ===");
Console.WriteLine("1) Створити новий XLSX");
Console.WriteLine("2) Відкрити XLSX і зчитати Total (з E6)");
Console.Write("Вибір: ");
var choice = Console.ReadLine()?.Trim();

if (choice == "1")
{
    var usage = ReadUsage();
    Console.Write("Вкажи шлях для збереження (наприклад ./result.xlsx): ");
    var path = Console.ReadLine()?.Trim();
    if (string.IsNullOrWhiteSpace(path))
    {
        Console.WriteLine("Шлях не задано.");
        return;
    }

    ExcelService.CreateWorkbook(path, tariffs, usage);
    Console.WriteLine($"OK. Файл створено: {path}");
}
else if (choice == "2")
{
    Console.Write("Вкажи шлях до існуючого XLSX: ");
    var path = Console.ReadLine()?.Trim();
    if (string.IsNullOrWhiteSpace(path))
    {
        Console.WriteLine("Шлях не задано.");
        return;
    }

    var total = ExcelService.LoadTotal(path);
    Console.WriteLine($"Total (E6) = {total.ToString(CultureInfo.InvariantCulture)}");
}
else
{
    Console.WriteLine("Невірний вибір.");
}

static UsageInput ReadUsage()
{
    double ReadDouble(string prompt)
    {
        while (true)
        {
            Console.Write(prompt);
            var s = (Console.ReadLine() ?? "").Trim().Replace(',', '.');
            if (double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out var v) && v >= 0)
                return v;

            Console.WriteLine("Некоректне число. Повтори.");
        }
    }

    var e = ReadDouble("Електроенергія (кВт·год): ");
    var w = ReadDouble("Вода (м³): ");
    var g = ReadDouble("Газ (м³): ");

    return new UsageInput(e, w, g);
}