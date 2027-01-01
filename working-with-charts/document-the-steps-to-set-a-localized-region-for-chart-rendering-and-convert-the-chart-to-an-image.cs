// Title: Set French localization for an Aspose.Cells chart and export it as a 300 DPI PNG image in C#
// Common Searches: how to use ChartGlobalizationSettings to localize Aspose.Cells chart titles in C# | export an Aspose.Cells chart as a 300 DPI PNG image in .NET | render a column chart with French labels to an image using Aspose.Cells | set custom axis titles for an Aspose.Cells chart programmatically | save Aspose.Cells chart as high resolution PNG file from memory stream
// Tags: chart globalization settings Aspose.Cells | render chart to PNG Aspose.Cells | high DPI chart image export Aspose.Cells | programmatic chart title localization Aspose.Cells | Excel chart image generation C# Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace ChartLocalizationDemo
{
    // Custom globalization settings for charts – this example uses French strings.
    // The example creates a new workbook, adds sample product data, inserts a column chart, applies a custom FrenchChartGlobalizationSettings class to set French titles for the chart and its axes, configures ImageOrPrintOptions for a 300 DPI PNG, renders the chart to a MemoryStream, writes the stream to LocalizedChart.png, and saves the workbook as LocalizedChartWorkbook.xlsx to verify the localized chart in Excel.
    public class FrenchChartGlobalizationSettings : ChartGlobalizationSettings
    {
        public override string GetChartTitleName() => "Titre du graphique";
        public override string GetAxisTitleName() => "Titre de l'axe";
        public override string GetSeriesName() => "Série";
        public override string GetLegendIncreaseName() => "Augmentation";
        public override string GetLegendDecreaseName() => "Diminution";
        public override string GetLegendTotalName() => "Total";
        public override string GetOtherName() => "Autre";
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate sample data for the chart.
                sheet.Cells["A1"].PutValue("Produit");
                sheet.Cells["A2"].PutValue("Pomme");
                sheet.Cells["A3"].PutValue("Orange");
                sheet.Cells["A4"].PutValue("Banane");

                sheet.Cells["B1"].PutValue("Ventes");
                sheet.Cells["B2"].PutValue(1500);
                sheet.Cells["B3"].PutValue(1200);
                sheet.Cells["B4"].PutValue(1800);

                // 3. Add a column chart.
                int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 20, 8);
                Chart chart = sheet.Charts[chartIndex];

                // 4. Set the data source for the chart.
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // 5. Use custom (French) globalization settings to set titles.
                FrenchChartGlobalizationSettings frSettings = new FrenchChartGlobalizationSettings();
                chart.Title.Text = frSettings.GetChartTitleName();
                chart.ValueAxis.Title.Text = frSettings.GetAxisTitleName();
                chart.CategoryAxis.Title.Text = frSettings.GetAxisTitleName();

                // 6. Prepare image options – 300 DPI PNG.
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Png,
                    HorizontalResolution = 300,
                    VerticalResolution = 300,
                    OnePagePerSheet = true
                };

                // 7. Render the chart to an image and save it.
                string outputImagePath = "LocalizedChart.png";
                using (MemoryStream imgStream = new MemoryStream())
                {
                    chart.ToImage(imgStream, imgOptions);
                    File.WriteAllBytes(outputImagePath, imgStream.ToArray());
                }

                // 8. Save the workbook to verify the chart looks localized when opened in Excel.
                string workbookPath = "LocalizedChartWorkbook.xlsx";
                workbook.Save(workbookPath, SaveFormat.Xlsx);

                Console.WriteLine($"Chart image saved to: {Path.GetFullPath(outputImagePath)}");
                Console.WriteLine($"Workbook saved to: {Path.GetFullPath(workbookPath)}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the localized chart image:");
                Console.WriteLine(ex.ToString());
            }
        }
    }
}
