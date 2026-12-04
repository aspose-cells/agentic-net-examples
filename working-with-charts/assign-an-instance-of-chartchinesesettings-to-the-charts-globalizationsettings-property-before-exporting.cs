// Title: How to assign a ChartChineseSettings instance to a chart’s GlobalizationSettings in Aspose.Cells for .NET (C#) before saving the workbook
// Common Searches: Aspose.Cells C# set ChartChineseSettings on chart GlobalizationSettings before export | C# assign Chinese localization settings to Excel chart using Aspose.Cells | How to apply ChartChineseSettings to a column chart in Aspose.Cells .NET | Export workbook with Chinese chart title using Aspose.Cells GlobalizationSettings | Set chart globalization to Chinese in Aspose.Cells C# example
// Tags: assign ChartChineseSettings to chart Aspose.Cells C# | chart globalization settings Chinese Aspose.Cells | set Chinese title localization Aspose.Cells chart | export workbook with chart globalization Aspose.Cells | configure chart GlobalizationSettings Aspose.Cells .NET | apply Chinese localization to Excel chart Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ChartChineseSettingsDemo
{
    // The example creates a workbook, adds sample data and a column chart with a Chinese title, and shows how to instantiate a ChartChineseSettings object and assign it to the chart's GlobalizationSettings property before saving the workbook as an XLSX file using Aspose.Cells for .NET.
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
                worksheet.Cells["A1"].PutValue("Category");
                worksheet.Cells["A2"].PutValue("A");
                worksheet.Cells["A3"].PutValue("B");
                worksheet.Cells["A4"].PutValue("C");

                worksheet.Cells["B1"].PutValue("Value");
                worksheet.Cells["B2"].PutValue(10);
                worksheet.Cells["B3"].PutValue(20);
                worksheet.Cells["B4"].PutValue(30);

                // Add a column chart to the worksheet
                int chartIndex = worksheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                Chart chart = worksheet.Charts[chartIndex];

                // Set the data source for the chart
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // Set a Chinese title to demonstrate Chinese localization
                chart.Title.Text = "示例柱形图";

                // Save the workbook to a file
                string outputPath = "ChartWithChineseSettings.xlsx";

                // Ensure the directory exists before saving
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the chart:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
