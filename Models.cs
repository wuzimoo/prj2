namespace UtilityExcelMacDemo;

public record Tariff(string Service, string Unit, double PricePerUnit);
public record UsageInput(double ElectricityKwh, double WaterM3, double GasM3);