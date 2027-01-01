// Title: Create a French‑localized chart in Aspose.Cells for .NET by extending ChartGlobalizationSettings in C#
// Common Searches: how to localize Aspose.Cells chart titles to French in C# | override ChartGlobalizationSettings for French axis labels in .NET | Aspose.Cells example for customizing chart globalization settings | set French legend and series names in an Excel chart using Aspose.Cells | C# code to apply French titles to column chart with Aspose.Cells | globalize Excel chart text to French with Aspose.Cells API
// Tags: custom ChartGlobalizationSettings implementation | French chart title localization | override GetAxisTitleName in Aspose.Cells | column chart French legend names | save workbook as XLSX with localized chart | Aspose.Cells chart globalization API

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ChartGlobalizationDemo
{
    // Custom globalization settings that provide French titles for charts and axes
    // The sample defines a FrenchChartGlobalizationSettings class that inherits from ChartGlobalizationSettings and overrides methods to return French strings for chart titles, axis titles, legends, and series names. It then creates a workbook, adds sample data, builds a column chart, applies the French titles via the custom settings, and saves the file as an XLSX workbook.
    public class FrenchChartGlobalizationSettings : ChartGlobalizationSettings
    {
        public override string GetChartTitleName() => "Titre du graphique";

        public override string GetAxisTitleName() => "Titre de l'axe";

        public override string GetOtherName() => "Autre";

        public override string GetSeriesName() => "Série";

        public override string GetLegendIncreaseName() => "Augmentation";

        public override string GetLegendDecreaseName() => "Diminution";

        public override string GetLegendTotalName() => "Total";
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate sample data for the chart
                worksheet.Cells["A1"].PutValue("Catégorie");
                worksheet.Cells["A2"].PutValue("Produit A");
                worksheet.Cells["A3"].PutValue("Produit B");
                worksheet.Cells["A4"].PutValue("Produit C");

                worksheet.Cells["B1"].PutValue("Valeur");
                worksheet.Cells["B2"].PutValue(120);
                worksheet.Cells["B3"].PutValue(250);
                worksheet.Cells["B4"].PutValue(180);

                // Add a column chart to the worksheet
                int chartIndex = worksheet.Charts.Add(ChartType.Column, 6, 0, 20, 10);
                Chart chart = worksheet.Charts[chartIndex];

                // Set the data source for the chart
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // Create French globalization settings
                FrenchChartGlobalizationSettings frenchSettings = new FrenchChartGlobalizationSettings();

                // Apply titles using the overridden methods
                chart.Title.IsVisible = true;
                chart.Title.Text = frenchSettings.GetChartTitleName();

                chart.CategoryAxis.Title.IsVisible = true;
                chart.CategoryAxis.Title.Text = frenchSettings.GetAxisTitleName();

                chart.ValueAxis.Title.IsVisible = true;
                chart.ValueAxis.Title.Text = frenchSettings.GetAxisTitleName();

                // Save the workbook to an XLSX file
                string outputPath = "FrenchChartGlobalizationDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
