using ClosedXML.Excel;
using System.Globalization;

namespace UtilityExcelMacDemo;

/// <summary>
/// Cross-platform alternative to Excel Interop (COM) for macOS.
/// Creates/loads XLSX using ClosedXML.
/// NOTE: This is NOT COM automation. It's a file-based approach.
/// </summary>
public static class ExcelService
{
    public static void CreateWorkbook(string path, IReadOnlyList<Tariff> tariffs, UsageInput usage)
    {
        using var wb = new XLWorkbook();

        // Sheet 1: тарифи
        var wsTariffs = wb.Worksheets.Add("тарифи");
        wsTariffs.Cell("A1").Value = "Комунальні тарифи";
        wsTariffs.Cell("A1").Style.Font.Bold = true;

        wsTariffs.Cell("A3").Value = "Послуга";
        wsTariffs.Cell("B3").Value = "Одиниця";
        wsTariffs.Cell("C3").Value = "Тариф";
        wsTariffs.Range("A3:C3").Style.Font.Bold = true;

        int row = 4;
        foreach (var t in tariffs)
        {
            wsTariffs.Cell(row, 1).Value = t.Service;
            wsTariffs.Cell(row, 2).Value = t.Unit;
            wsTariffs.Cell(row, 3).Value = t.PricePerUnit;
            row++;
        }
        wsTariffs.Columns().AdjustToContents();

        // Sheet 2: розрахунки
        var wsCalc = wb.Worksheets.Add("розрахунки");
        wsCalc.Cell("A1").Value = "Розрахунки за комунальні послуги";
        wsCalc.Cell("A1").Style.Font.Bold = true;

        wsCalc.Cell("A3").Value = "Послуга";
        wsCalc.Cell("B3").Value = "Показник";
        wsCalc.Cell("C3").Value = "Тариф";
        wsCalc.Cell("D3").Value = "Сума";
        wsCalc.Range("A3:D3").Style.Font.Bold = true;

        var eTariff = tariffs[0].PricePerUnit;
        var wTariff = tariffs[1].PricePerUnit;
        var gTariff = tariffs[2].PricePerUnit;

        var eSum = eTariff * usage.ElectricityKwh;
        var wSum = wTariff * usage.WaterM3;
        var gSum = gTariff * usage.GasM3;
        var total = eSum + wSum + gSum;

        // rows
        WriteRow(wsCalc, 4, tariffs[0].Service, usage.ElectricityKwh, eTariff, eSum);
        WriteRow(wsCalc, 5, tariffs[1].Service, usage.WaterM3,        wTariff, wSum);
        WriteRow(wsCalc, 6, tariffs[2].Service, usage.GasM3,          gTariff, gSum);

        wsCalc.Cell("C8").Value = "Разом:";
        wsCalc.Cell("C8").Style.Font.Bold = true;
        wsCalc.Cell("D8").Value = total;
        wsCalc.Cell("D8").Style.Font.Bold = true;

        // For easy demo loading: write total to E6 as well (like in previous version)
        wsCalc.Cell("E6").Value = total;

        wsCalc.Columns().AdjustToContents();

        wb.SaveAs(path);
    }

    public static double LoadTotal(string path)
    {
        using var wb = new XLWorkbook(path);
        var ws = wb.Worksheet("розрахунки");
        // Reads the same cell used in our demo: E6
        return ws.Cell("E6").GetDouble();
    }

    private static void WriteRow(IXLWorksheet ws, int row, string service, double usage, double tariff, double sum)
    {
        ws.Cell(row, 1).Value = service;
        ws.Cell(row, 2).Value = usage;
        ws.Cell(row, 3).Value = tariff;
        ws.Cell(row, 4).Value = sum;
    }
}