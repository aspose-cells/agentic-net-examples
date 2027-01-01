// Title: How to localize Aspose.Cells chart titles, legends, and axis units using a custom ChartGlobalizationSettings class in C#
// Common Searches: C# example for translating Aspose.Cells chart labels to Spanish with ChartGlobalizationSettings | apply custom ChartGlobalizationSettings to change axis unit names in an Aspose.Cells column chart | override GetChartTitleName in Aspose.Cells to localize chart title text | use derived ChartGlobalizationSettings to set legend and series names in an Aspose.Cells workbook | Aspose.Cells chart localization tutorial for multiple languages
// Tags: custom ChartGlobalizationSettings implementation C# | Aspose.Cells chart text localization | chart axis unit translation Aspose.Cells | Spanish chart labels Aspose.Cells | override chart globalization methods .NET

using System;
using System.Collections.Generic;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ChartGlobalizationDemo
{
    // Derived class that provides translated strings for chart components.
    // The sample defines MyChartGlobalizationSettings, a subclass of ChartGlobalizationSettings that provides English, Spanish, and French translations for chart components. It overrides methods such as GetChartTitleName and GetAxisUnitName, creates a workbook with sample sales data, adds a column chart, instantiates the settings for Spanish, and manually assigns the translated title, series name, and legend position before saving the workbook as Chart_Globalization_Spanish.xlsx.
    public class MyChartGlobalizationSettings : ChartGlobalizationSettings
    {
        private readonly string _language;
        private readonly Dictionary<string, Dictionary<string, string>> _translations;

        public MyChartGlobalizationSettings(string language)
        {
            _language = language?.ToLowerInvariant() ?? "en";

            // Simple in‑code translation table. Extend as needed.
            _translations = new Dictionary<string, Dictionary<string, string>>(StringComparer.OrdinalIgnoreCase)
            {
                {
                    "en", new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
                    {
                        { "ChartTitle", "Sales Overview" },
                        { "Series", "Series" },
                        { "LegendIncrease", "Increase" },
                        { "LegendDecrease", "Decrease" },
                        { "LegendTotal", "Total" },
                        { "Other", "Other" },
                        { "AxisTitle", "Value Axis" },
                        { "AxisUnitHundreds", "Hundreds" },
                        { "AxisUnitThousands", "Thousands" },
                        { "AxisUnitMillions", "Millions" },
                        { "AxisUnitPercentage", "Percent" }
                    }
                },
                {
                    "es", new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
                    {
                        { "ChartTitle", "Resumen de Ventas" },
                        { "Series", "Serie" },
                        { "LegendIncrease", "Incremento" },
                        { "LegendDecrease", "Disminución" },
                        { "LegendTotal", "Total" },
                        { "Other", "Otro" },
                        { "AxisTitle", "Eje de Valores" },
                        { "AxisUnitHundreds", "Cientos" },
                        { "AxisUnitThousands", "Miles" },
                        { "AxisUnitMillions", "Millones" },
                        { "AxisUnitPercentage", "Porcentaje" }
                    }
                },
                {
                    "fr", new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
                    {
                        { "ChartTitle", "Aperçu des Ventes" },
                        { "Series", "Série" },
                        { "LegendIncrease", "Augmentation" },
                        { "LegendDecrease", "Diminution" },
                        { "LegendTotal", "Total" },
                        { "Other", "Autre" },
                        { "AxisTitle", "Axe des Valeurs" },
                        { "AxisUnitHundreds", "Centaines" },
                        { "AxisUnitThousands", "Milliers" },
                        { "AxisUnitMillions", "Millions" },
                        { "AxisUnitPercentage", "Pourcentage" }
                    }
                }
            };
        }

        private string Translate(string key)
        {
            if (_translations.TryGetValue(_language, out var dict) && dict.TryGetValue(key, out var value))
                return value;

            // Fallback to English if translation missing.
            if (_translations["en"].TryGetValue(key, out var fallback))
                return fallback;

            return key; // ultimate fallback
        }

        public override string GetChartTitleName() => Translate("ChartTitle");
        public override string GetSeriesName() => Translate("Series");
        public override string GetLegendIncreaseName() => Translate("LegendIncrease");
        public override string GetLegendDecreaseName() => Translate("LegendDecrease");
        public override string GetLegendTotalName() => Translate("LegendTotal");
        public override string GetOtherName() => Translate("Other");
        public override string GetAxisTitleName() => Translate("AxisTitle");

        public override string GetAxisUnitName(DisplayUnitType type)
        {
            return type switch
            {
                DisplayUnitType.Hundreds => Translate("AxisUnitHundreds"),
                DisplayUnitType.Thousands => Translate("AxisUnitThousands"),
                DisplayUnitType.Millions => Translate("AxisUnitMillions"),
                DisplayUnitType.Percentage => Translate("AxisUnitPercentage"),
                _ => base.GetAxisUnitName(type)
            };
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a workbook and populate sample data.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                sheet.Cells["A1"].PutValue("Month");
                sheet.Cells["A2"].PutValue("Jan");
                sheet.Cells["A3"].PutValue("Feb");
                sheet.Cells["A4"].PutValue("Mar");

                sheet.Cells["B1"].PutValue("Sales");
                sheet.Cells["B2"].PutValue(12000);
                sheet.Cells["B3"].PutValue(15000);
                sheet.Cells["B4"].PutValue(17000);

                // 2. Add a column chart.
                int chartIdx = sheet.Charts.Add(ChartType.Column, 6, 0, 20, 15);
                Chart chart = sheet.Charts[chartIdx];
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // 3. Create a derived globalization settings instance for Spanish.
                MyChartGlobalizationSettings spanishSettings = new MyChartGlobalizationSettings("es");

                // 4. Apply translations manually (fallback if GlobalizationSettings property is unavailable).
                // Set chart title.
                chart.Title.Text = spanishSettings.GetChartTitleName();

                // Set series name (if a single series is present).
                if (chart.NSeries.Count > 0)
                {
                    chart.NSeries[0].Name = spanishSettings.GetSeriesName();
                }

                // Optional: configure legend position if needed.
                if (chart.Legend != null)
                {
                    chart.Legend.Position = LegendPositionType.Right;
                }

                // 5. Save the workbook.
                string outFile = "Chart_Globalization_Spanish.xlsx";
                workbook.Save(outFile);
                Console.WriteLine($"Workbook saved successfully to '{outFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
