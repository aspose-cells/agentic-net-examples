// Title: Duplicate a column chart, change its legend position, and save both charts in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# duplicate an existing chart and set legend to right | How to copy a column chart and modify legend placement with Aspose.Cells .NET | Create two charts with different legend positions in the same worksheet using Aspose.Cells | C# code to clone a chart and change its legend location before saving workbook | Aspose.Cells example for duplicating a chart and customizing legend alignment
// Tags: replicate chart Aspose.Cells C# | set legend position right Aspose.Cells | multiple column charts worksheet Aspose.Cells | export workbook with charts Aspose.Cells | chart legend alignment .NET | copy chart data series Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace DuplicateChartDemo
{
    // The sample creates a workbook, adds sample data, inserts an original column chart with a bottom legend, replicates the chart, moves the duplicated chart's legend to the right, adds a custom title, and saves the file as DuplicatedChartDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            const string outputPath = "DuplicatedChartDemo.xlsx";

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // -------------------------------------------------
                // 1. Populate sample data for the chart
                // -------------------------------------------------
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("A");
                sheet.Cells["A3"].PutValue("B");
                sheet.Cells["A4"].PutValue("C");

                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["B3"].PutValue(20);
                sheet.Cells["B4"].PutValue(30);

                // -------------------------------------------------
                // 2. Add the original chart (Column chart)
                // -------------------------------------------------
                int originalChartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                Chart originalChart = sheet.Charts[originalChartIndex];

                // Set the data range for the chart
                originalChart.NSeries.Add("B2:B4", true);
                originalChart.NSeries.CategoryData = "A2:A4";

                // Ensure the legend is visible and positioned at the bottom
                originalChart.ShowLegend = true;
                originalChart.Legend.Position = LegendPositionType.Bottom;

                // -------------------------------------------------
                // 3. Add a duplicated chart with the same data and type
                // -------------------------------------------------
                int duplicatedChartIndex = sheet.Charts.Add(ChartType.Column, 22, 0, 39, 8);
                Chart duplicatedChart = sheet.Charts[duplicatedChartIndex];

                // Copy data range and basic settings manually
                duplicatedChart.NSeries.Add("B2:B4", true);
                duplicatedChart.NSeries.CategoryData = "A2:A4";
                duplicatedChart.ShowLegend = originalChart.ShowLegend;

                // -------------------------------------------------
                // 4. Modify the duplicated chart's legend position
                // -------------------------------------------------
                duplicatedChart.Legend.Position = LegendPositionType.Right;
                duplicatedChart.Title.Text = "Duplicated Chart (Legend Right)";
                duplicatedChart.Title.Font.IsBold = true;
                duplicatedChart.Title.Font.Size = 14;

                // -------------------------------------------------
                // 5. Save the workbook
                // -------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine($"Original chart index: {originalChartIndex}");
                Console.WriteLine($"Duplicated chart index: {duplicatedChartIndex}");
                Console.WriteLine($"Original legend position: {originalChart.Legend.Position}");
                Console.WriteLine($"Duplicated legend position: {duplicatedChart.Legend.Position}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
