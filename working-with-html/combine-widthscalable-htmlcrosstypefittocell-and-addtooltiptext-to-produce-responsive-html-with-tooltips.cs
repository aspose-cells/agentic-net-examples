using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ResponsiveChartWithTooltips
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and obtain the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate sample data for the chart.
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");

                string[] categories = { "Alpha", "Beta", "Gamma", "Delta" };
                double[] values = { 45.2, 78.5, 62.3, 90.1 };

                for (int i = 0; i < categories.Length; i++)
                {
                    sheet.Cells[i + 2, 0].PutValue(categories[i]);   // Column A
                    sheet.Cells[i + 2, 1].PutValue(values[i]);      // Column B
                }

                // 3. Add a column chart to the worksheet.
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data source for the chart.
                chart.NSeries.Add("B2:B5", true);               // Values
                chart.NSeries.CategoryData = "A2:A5";           // Categories

                // 4. Configure data labels to act as tooltips.
                // Enabling both category name and value provides tooltip‑like information.
                chart.NSeries[0].DataLabels.ShowCategoryName = true;
                chart.NSeries[0].DataLabels.ShowValue = true;

                // 5. Configure HTML save options for responsive output.
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Embed images as Base64 to keep a single HTML file.
                    ExportImagesAsBase64 = true,
                    // Make the chart responsive.
                    WidthScalable = true
                    // Note: HtmlCrossType property is not available in this version of Aspose.Cells.
                };

                // 6. Save the workbook as an HTML file.
                string outputPath = "ResponsiveChart.html";

                // Ensure the directory exists before saving (if a directory part is present).
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, htmlOptions);

                Console.WriteLine($"HTML file saved successfully to '{outputPath}'.");
                Console.WriteLine("Open the file in a browser to see a responsive chart with tooltips.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while generating the responsive HTML chart:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}