// Title: Preview culture‑specific subtotal and chart labels in an Aspose.Cells workbook using C#
// Common Searches: C# Aspose.Cells customize pivot table total label language with CultureInfo | How to localize chart titles and axis labels in Aspose.Cells for French and German | Apply custom worksheet globalization settings to show localized subtotal and grand total in Excel | Aspose.Cells example for previewing culture‑aware labels in pivot tables and charts | SettableGlobalizationSettings implementation for Excel workbook localization in .NET
// Tags: custom worksheet globalization Aspose.Cells | pivot table subtotal label localization .NET | chart title culture translation Aspose.Cells | Excel workbook culture preview C# | SettableGlobalizationSettings usage example

using System;
using System.Globalization;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Pivot;

namespace CulturePreviewDemo
{
    // Custom globalization settings for worksheet (subtotal/total labels)
    // The program prompts for a culture code, creates custom globalization classes that translate subtotal, total, grand total, chart titles, axis titles, legend entries, and series names for French and German. It applies these settings to a workbook, builds a sample pivot table to demonstrate localized subtotal and grand total labels, generates a column chart with localized titles and series name, prints the localized strings to the console, calculates formulas, and saves the file as CulturePreview_<culture>.xlsx for visual verification.
    public class CustomWorksheetGlobalizationSettings : SettableGlobalizationSettings
    {
        private readonly CultureInfo _culture;

        public CustomWorksheetGlobalizationSettings(CultureInfo culture)
        {
            _culture = culture;
        }

        // Override total name (e.g., "Total")
        public override string GetTotalName(ConsolidationFunction functionType)
        {
            // Simple mapping – you can extend with more functions if needed
            string baseName = functionType switch
            {
                ConsolidationFunction.Sum => "Total",
                ConsolidationFunction.Average => "Average",
                ConsolidationFunction.Count => "Count",
                ConsolidationFunction.Max => "Maximum",
                ConsolidationFunction.Min => "Minimum",
                _ => "Total"
            };

            return Translate(baseName);
        }

        // Override grand total name (e.g., "Grand Total")
        public override string GetGrandTotalName(ConsolidationFunction functionType)
        {
            string baseName = functionType switch
            {
                ConsolidationFunction.Sum => "Grand Total",
                ConsolidationFunction.Average => "Grand Average",
                ConsolidationFunction.Count => "Grand Count",
                ConsolidationFunction.Max => "Grand Maximum",
                ConsolidationFunction.Min => "Grand Minimum",
                _ => "Grand Total"
            };

            return Translate(baseName);
        }

        // Helper to translate a plain English string using CultureInfo (fallback to original)
        private string Translate(string english)
        {
            // For demonstration we handle a few cultures manually.
            // In a real scenario you would use resource files or a localization library.
            if (_culture.Name.Equals("fr-FR", StringComparison.OrdinalIgnoreCase))
            {
                return english switch
                {
                    "Total" => "Total",
                    "Average" => "Moyenne",
                    "Count" => "Compte",
                    "Maximum" => "Maximum",
                    "Minimum" => "Minimum",
                    "Grand Total" => "Total Général",
                    "Grand Average" => "Moyenne Générale",
                    "Grand Count" => "Compte Général",
                    "Grand Maximum" => "Maximum Général",
                    "Grand Minimum" => "Minimum Général",
                    _ => english
                };
            }
            else if (_culture.Name.Equals("de-DE", StringComparison.OrdinalIgnoreCase))
            {
                return english switch
                {
                    "Total" => "Summe",
                    "Average" => "Durchschnitt",
                    "Count" => "Anzahl",
                    "Maximum" => "Maximum",
                    "Minimum" => "Minimum",
                    "Grand Total" => "Gesamtsumme",
                    "Grand Average" => "Gesamtdurchschnitt",
                    "Grand Count" => "Gesamtanzahl",
                    "Grand Maximum" => "Gesamtmaximum",
                    "Grand Minimum" => "Gesamtminimum",
                    _ => english
                };
            }
            // Default: return English
            return english;
        }
    }

    // Custom globalization settings for charts (labels, titles, legend entries)
    public class CustomChartGlobalizationSettings : ChartGlobalizationSettings
    {
        private readonly CultureInfo _culture;

        public CustomChartGlobalizationSettings(CultureInfo culture)
        {
            _culture = culture;
        }

        public override string GetChartTitleName()
        {
            return Translate("Chart Title");
        }

        public override string GetAxisTitleName()
        {
            return Translate("Axis Title");
        }

        public override string GetLegendIncreaseName()
        {
            return Translate("Increase");
        }

        public override string GetLegendDecreaseName()
        {
            return Translate("Decrease");
        }

        public override string GetOtherName()
        {
            return Translate("Other");
        }

        public override string GetSeriesName()
        {
            return Translate("Series");
        }

        private string Translate(string english)
        {
            if (_culture.Name.Equals("fr-FR", StringComparison.OrdinalIgnoreCase))
            {
                return english switch
                {
                    "Chart Title" => "Titre du graphique",
                    "Axis Title" => "Titre de l'axe",
                    "Increase" => "Augmentation",
                    "Decrease" => "Diminution",
                    "Other" => "Autre",
                    "Series" => "Série",
                    _ => english
                };
            }
            else if (_culture.Name.Equals("de-DE", StringComparison.OrdinalIgnoreCase))
            {
                return english switch
                {
                    "Chart Title" => "Diagrammtitel",
                    "Axis Title" => "Achsentitel",
                    "Increase" => "Zunahme",
                    "Decrease" => "Abnahme",
                    "Other" => "Andere",
                    "Series" => "Serie",
                    _ => english
                };
            }
            // Default: English
            return english;
        }
    }

    class Program
    {
        static void Main()
        {
            Console.WriteLine("Enter culture code (e.g., en-US, fr-FR, de-DE):");
            string cultureInput = Console.ReadLine()?.Trim();

            if (string.IsNullOrEmpty(cultureInput))
            {
                Console.WriteLine("No culture entered. Exiting.");
                return;
            }

            CultureInfo culture;
            try
            {
                culture = new CultureInfo(cultureInput);
            }
            catch (CultureNotFoundException)
            {
                Console.WriteLine($"Culture '{cultureInput}' is not recognized. Using invariant culture.");
                culture = CultureInfo.InvariantCulture;
            }

            // Create a new workbook and fill sample data
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Sample data for pivot table and chart
            cells["A1"].PutValue("Category");
            cells["B1"].PutValue("Item");
            cells["C1"].PutValue("Quantity");
            cells["A2"].PutValue("Fruit");
            cells["B2"].PutValue("Apple");
            cells["C2"].PutValue(10);
            cells["A3"].PutValue("Fruit");
            cells["B3"].PutValue("Banana");
            cells["C3"].PutValue(15);
            cells["A4"].PutValue("Vegetable");
            cells["B4"].PutValue("Carrot");
            cells["C4"].PutValue(7);
            cells["A5"].PutValue("Vegetable");
            cells["B5"].PutValue("Tomato");
            cells["C5"].PutValue(12);

            // ------------------------------
            // 1. Apply worksheet globalization (subtotal/total labels)
            // ------------------------------
            var wsGlobalization = new CustomWorksheetGlobalizationSettings(culture);
            workbook.Settings.GlobalizationSettings = wsGlobalization;

            // Create a pivot table to demonstrate subtotal/total labels
            int pivotIndex = sheet.PivotTables.Add("A1:C5", "E1", "PivotDemo");
            PivotTable pivot = sheet.PivotTables[pivotIndex];
            pivot.AddFieldToArea(PivotFieldType.Row, 0);      // Category
            pivot.AddFieldToArea(PivotFieldType.Row, 1);      // Item
            pivot.AddFieldToArea(PivotFieldType.Data, 2);     // Quantity
            pivot.DataFields[0].Function = ConsolidationFunction.Sum;

            // ------------------------------
            // 2. Create a chart and apply chart globalization settings
            // ------------------------------
            int chartIndex = sheet.Charts.Add(ChartType.Column, 12, 0, 25, 15);
            Chart chart = sheet.Charts[chartIndex];
            chart.NSeries.Add("C2:C5", true);
            chart.NSeries.CategoryData = "B2:B5";

            var chartGlobalization = new CustomChartGlobalizationSettings(culture);

            // Apply localized titles and legend entries
            chart.Title.Text = chartGlobalization.GetChartTitleName();
            chart.Title.Font.Size = 12;
            chart.Title.Font.IsBold = true;

            chart.ValueAxis.Title.Text = chartGlobalization.GetAxisTitleName();
            chart.CategoryAxis.Title.Text = chartGlobalization.GetAxisTitleName();

            // Set series name using globalization
            chart.NSeries[0].Name = chartGlobalization.GetSeriesName();

            // Legend entries (increase/decrease) are not directly settable,
            // but we can demonstrate by adding a dummy series to show the names.
            // For simplicity, we just output the names to console.
            Console.WriteLine("\n--- Chart Localization Preview ---");
            Console.WriteLine($"Chart Title: {chart.Title.Text}");
            Console.WriteLine($"Axis Title: {chart.ValueAxis.Title.Text}");
            Console.WriteLine($"Series Name: {chart.NSeries[0].Name}");
            Console.WriteLine($"Legend Increase: {chartGlobalization.GetLegendIncreaseName()}");
            Console.WriteLine($"Legend Decrease: {chartGlobalization.GetLegendDecreaseName()}");
            Console.WriteLine($"Other Label: {chartGlobalization.GetOtherName()}");

            // ------------------------------
            // 3. Calculate formulas and save workbook
            // ------------------------------
            workbook.CalculateFormula();

            string outputFile = $"CulturePreview_{culture.Name}.xlsx";
            workbook.Save(outputFile, SaveFormat.Xlsx);

            // Display subtotal/total label preview
            Console.WriteLine("\n--- Subtotal/Total Labels Preview ---");
            Console.WriteLine($"Total Name (Sum): {wsGlobalization.GetTotalName(ConsolidationFunction.Sum)}");
            Console.WriteLine($"Grand Total Name (Sum): {wsGlobalization.GetGrandTotalName(ConsolidationFunction.Sum)}");
            Console.WriteLine($"Total Name (Average): {wsGlobalization.GetTotalName(ConsolidationFunction.Average)}");
            Console.WriteLine($"Grand Total Name (Average): {wsGlobalization.GetGrandTotalName(ConsolidationFunction.Average)}");

            Console.WriteLine($"\nWorkbook saved as '{outputFile}'. Open it in Excel to see the localized subtotal and chart labels.");
        }
    }
}
