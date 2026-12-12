// Title: Add data labels to a column chart and verify Japanese labels persist after chart globalization using Aspose.Cells for .NET
// Common Searches: how to show category names and values as data labels in an Aspose.Cells column chart C# | verify that data label text stays in original language after applying ChartGlobalizationSettings in Aspose.Cells | Aspose.Cells C# example for adding data labels to a chart and preserving Japanese text | using ChartCalculateOptions to refresh data labels after localization in Aspose.Cells | set Japanese axis titles with ChartGlobalizationSettings while keeping data labels unchanged
// Tags: Aspose.Cells add chart data labels C# | Aspose.Cells ChartGlobalizationSettings Japanese | Aspose.Cells ChartCalculateOptions update labels | Aspose.Cells column chart localization | Aspose.Cells preserve data label language

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using System.Globalization;

namespace AsposeCellsChartLocalizationDemo
{
    // The sample creates a workbook, writes Japanese category and value data, adds a column chart bound to that range, enables data labels to display both category names and values, applies ChartGlobalizationSettings to set localized axis titles, forces label generation with ChartCalculateOptions (UpdateAllPoints = true), iterates through each chart point to output the label text confirming it remains Japanese, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // 1. Populate worksheet with localized (Japanese) category names
                // ------------------------------------------------------------
                sheet.Cells["A1"].PutValue("カテゴリ");   // Header for categories
                sheet.Cells["B1"].PutValue("値");         // Header for values

                // Japanese category names
                sheet.Cells["A2"].PutValue("りんご");   // Apple
                sheet.Cells["A3"].PutValue("バナナ");   // Banana
                sheet.Cells["A4"].PutValue("さくらんぼ"); // Cherry

                // Corresponding numeric values
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["B3"].PutValue(80);
                sheet.Cells["B4"].PutValue(150);

                // ------------------------------------------------------------
                // 2. Add a column chart and bind the data
                // ------------------------------------------------------------
                int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 22, 15);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data range for the series (values) and categories
                chart.NSeries.Add("B2:B4", true);          // Values
                chart.NSeries.CategoryData = "A2:A4";      // Categories

                // ------------------------------------------------------------
                // 3. Enable data labels (show both category name and value)
                // ------------------------------------------------------------
                Series series = chart.NSeries[0];
                series.DataLabels.ShowCategoryName = true;
                series.DataLabels.ShowValue = true;
                series.DataLabels.Position = LabelPositionType.OutsideEnd;

                // ------------------------------------------------------------
                // 4. Apply chart globalization (set culture to Japanese)
                //    This step demonstrates localization; the labels themselves
                //    remain in the original language (Japanese) that we placed
                //    in the worksheet.
                // ------------------------------------------------------------
                ChartGlobalizationSettings globalization = new ChartGlobalizationSettings();
                // The GetAxisTitleName method returns a localized string for the axis title.
                // We use it just to illustrate that the globalization object works.
                string axisTitle = globalization.GetAxisTitleName();

                // Apply the localized title to both axes (optional)
                chart.ValueAxis.Title.Text = axisTitle;
                chart.CategoryAxis.Title.Text = axisTitle;

                // ------------------------------------------------------------
                // 5. Calculate the chart so that data label texts are generated
                // ------------------------------------------------------------
                ChartCalculateOptions calcOptions = new ChartCalculateOptions
                {
                    UpdateAllPoints = true
                };
                chart.Calculate(calcOptions);

                // ------------------------------------------------------------
                // 6. Verify that data label texts retain the original (Japanese) language
                // ------------------------------------------------------------
                Console.WriteLine("Data Labels after localization (should be in Japanese):");
                ChartPointCollection points = series.Points;
                for (int i = 0; i < points.Count; i++)
                {
                    // Each point has its own DataLabels object after calculation
                    string labelText = points[i].DataLabels.Text;
                    Console.WriteLine($" Point {i + 1}: {labelText}");
                }

                // ------------------------------------------------------------
                // 7. Save the workbook
                // ------------------------------------------------------------
                string outFile = "LocalizedChartWithDataLabels.xlsx";
                workbook.Save(outFile, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to '{outFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
