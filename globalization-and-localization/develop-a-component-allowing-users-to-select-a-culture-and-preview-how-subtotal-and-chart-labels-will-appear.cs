// Title: How to build a culture‑aware preview of subtotal and chart labels using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# display pivot table subtotal label in French culture | localize chart title and legend entries with Aspose.Cells based on user‑selected locale | custom SettableGlobalizationSettings example for Excel export in multiple languages | preview localized workbook labels before saving with Aspose.Cells .NET | change grand total text in pivot table using Aspose.Cells globalization settings
// Tags: custom workbook globalization settings Aspose.Cells | chart globalization settings Aspose.Cells | pivot table subtotal localization C# | excel chart title localization .NET | culture specific Excel export Aspose.Cells

using System;
using System.Collections.Generic;
using System.Globalization;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Pivot;

namespace CulturePreviewDemo
{
    // Custom globalization settings for workbook (subtotal / grand total labels)
    // The sample prompts for a culture code, creates a workbook with sample data, adds a pivot table and a column chart, and applies custom SettableGlobalizationSettings and ChartGlobalizationSettings to translate subtotal, grand total, chart title, and legend labels. It prints the localized strings to the console for preview and saves the workbook as CulturePreview_<culture>.xlsx, demonstrating how to preview and export culture‑specific labels in Excel using Aspose.Cells for .NET.
    public class CustomWorkbookGlobalizationSettings : SettableGlobalizationSettings
    {
        private readonly CultureInfo _culture;
        private readonly Dictionary<string, string> _translations;

        public CustomWorkbookGlobalizationSettings(string cultureName)
        {
            _culture = new CultureInfo(cultureName);
            _translations = BuildTranslations(_culture);
        }

        private Dictionary<string, string> BuildTranslations(CultureInfo culture)
        {
            var dict = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

            if (culture.Name.Equals("fr-FR", StringComparison.OrdinalIgnoreCase))
            {
                dict["Total"] = "Total";
                dict["GrandTotal"] = "Total général";
            }
            else if (culture.Name.Equals("de-DE", StringComparison.OrdinalIgnoreCase))
            {
                dict["Total"] = "Summe";
                dict["GrandTotal"] = "Gesamtsumme";
            }
            else // default en-US
            {
                dict["Total"] = "Total";
                dict["GrandTotal"] = "Grand Total";
            }

            return dict;
        }

        public override string GetTotalName(ConsolidationFunction functionType)
        {
            return _translations.TryGetValue("Total", out var val) ? val : base.GetTotalName(functionType);
        }

        public override string GetGrandTotalName(ConsolidationFunction functionType)
        {
            return _translations.TryGetValue("GrandTotal", out var val) ? val : base.GetGrandTotalName(functionType);
        }
    }

    // Custom globalization settings for chart (title, other label, etc.)
    public class CustomChartGlobalizationSettings : ChartGlobalizationSettings
    {
        private readonly CultureInfo _culture;
        private readonly Dictionary<string, string> _translations;

        public CustomChartGlobalizationSettings(string cultureName)
        {
            _culture = new CultureInfo(cultureName);
            _translations = BuildTranslations(_culture);
        }

        private Dictionary<string, string> BuildTranslations(CultureInfo culture)
        {
            var dict = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

            if (culture.Name.Equals("fr-FR", StringComparison.OrdinalIgnoreCase))
            {
                dict["ChartTitle"] = "Titre du graphique";
                dict["Other"] = "Autre";
                dict["LegendIncrease"] = "Augmenter";
                dict["LegendDecrease"] = "Diminuer";
            }
            else if (culture.Name.Equals("de-DE", StringComparison.OrdinalIgnoreCase))
            {
                dict["ChartTitle"] = "Diagrammtitel";
                dict["Other"] = "Andere";
                dict["LegendIncrease"] = "Zunahme";
                dict["LegendDecrease"] = "Abnahme";
            }
            else // default en-US
            {
                dict["ChartTitle"] = "Chart Title";
                dict["Other"] = "Other";
                dict["LegendIncrease"] = "Increase";
                dict["LegendDecrease"] = "Decrease";
            }

            return dict;
        }

        public override string GetChartTitleName()
        {
            return _translations.TryGetValue("ChartTitle", out var val) ? val : base.GetChartTitleName();
        }

        public override string GetOtherName()
        {
            return _translations.TryGetValue("Other", out var val) ? val : base.GetOtherName();
        }

        public override string GetLegendIncreaseName()
        {
            return _translations.TryGetValue("LegendIncrease", out var val) ? val : base.GetLegendIncreaseName();
        }

        public override string GetLegendDecreaseName()
        {
            return _translations.TryGetValue("LegendDecrease", out var val) ? val : base.GetLegendDecreaseName();
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            Console.WriteLine("Enter culture code (e.g., en-US, fr-FR, de-DE):");
            string cultureCode = Console.ReadLine()?.Trim();

            if (string.IsNullOrEmpty(cultureCode))
            {
                Console.WriteLine("No culture entered – using default en-US.");
                cultureCode = "en-US";
            }

            // Validate culture
            try
            {
                _ = new CultureInfo(cultureCode);
            }
            catch (CultureNotFoundException)
            {
                Console.WriteLine($"Culture '{cultureCode}' not recognized. Falling back to en-US.");
                cultureCode = "en-US";
            }

            try
            {
                // Create workbook and fill sample data
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];
                Cells cells = ws.Cells;

                // Sample data for pivot table
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Region");
                cells["C1"].PutValue("Sales");

                string[] products = { "Apple", "Banana", "Apple", "Banana", "Apple" };
                string[] regions = { "North", "North", "South", "South", "East" };
                double[] sales = { 1200, 1500, 800, 950, 400 };

                for (int i = 0; i < products.Length; i++)
                {
                    cells[i + 1, 0].PutValue(products[i]);
                    cells[i + 1, 1].PutValue(regions[i]);
                    cells[i + 1, 2].PutValue(sales[i]);
                }

                // Add a pivot table (using the obsolete overload is acceptable for demo purposes)
                int pivotIndex = ws.PivotTables.Add("A1:C6", "E3", "PivotDemo");
                PivotTable pivot = ws.PivotTables[pivotIndex];
                pivot.AddFieldToArea(PivotFieldType.Row, 0);      // Product
                pivot.AddFieldToArea(PivotFieldType.Column, 1);   // Region
                pivot.AddFieldToArea(PivotFieldType.Data, 2);     // Sales
                pivot.DataFields[0].Function = ConsolidationFunction.Sum;

                // Apply custom workbook globalization settings
                wb.Settings.GlobalizationSettings = new CustomWorkbookGlobalizationSettings(cultureCode);

                // Create a simple chart
                int chartIdx = ws.Charts.Add(ChartType.Column, 15, 0, 30, 15);
                Chart chart = ws.Charts[chartIdx];
                chart.NSeries.Add("C2:C6", true);
                chart.NSeries.CategoryData = "A2:A6";

                // Prepare chart globalization settings (no direct property on Chart)
                var chartSettings = new CustomChartGlobalizationSettings(cultureCode);

                // Set chart title using the localized name
                chart.Title.Text = chartSettings.GetChartTitleName();

                // Recalculate formulas (pivot tables need calculation)
                wb.CalculateFormula();

                // Preview in console
                Console.WriteLine("\n--- Preview of Localized Labels ---");
                Console.WriteLine($"Workbook Total Name (Sum): {((CustomWorkbookGlobalizationSettings)wb.Settings.GlobalizationSettings).GetTotalName(ConsolidationFunction.Sum)}");
                Console.WriteLine($"Workbook Grand Total Name (Sum): {((CustomWorkbookGlobalizationSettings)wb.Settings.GlobalizationSettings).GetGrandTotalName(ConsolidationFunction.Sum)}");
                Console.WriteLine($"Chart Title: {chart.Title.Text}");
                Console.WriteLine($"Chart 'Other' Label: {chartSettings.GetOtherName()}");
                Console.WriteLine($"Chart Legend Increase: {chartSettings.GetLegendIncreaseName()}");
                Console.WriteLine($"Chart Legend Decrease: {chartSettings.GetLegendDecreaseName()}");

                // Save workbook
                string outFile = $"CulturePreview_{cultureCode}.xlsx";
                wb.Save(outFile, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved as '{outFile}'. Open it to see the localized subtotal and chart labels.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
