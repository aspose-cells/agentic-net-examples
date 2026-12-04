// Title: Clone a chart, customize its data label font, and insert the cloned chart into another worksheet using Aspose.Cells for .NET (C#)
// Common Searches: how to duplicate a chart and retain data label formatting with Aspose.Cells in C# | Aspose.Cells copy chart to a different worksheet and change label font color | C# example for cloning a column chart and setting data label font size and bold using Aspose.Cells | preserve data label style when moving a chart to a new sheet with Aspose.Cells | Aspose.Cells chart cloning and data label customization tutorial
// Tags: clone chart Aspose.Cells C# | modify chart data label font Aspose.Cells | copy chart to another worksheet Aspose.Cells | chart duplication with data label styling .NET | Aspose.Cells chart series formatting transfer

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace CloneChartDemo
{
    // The example creates a workbook with sample data, adds a column chart on the first worksheet, and customizes the first series' data labels (red color, size 12, bold, value display). It then adds a new worksheet, creates a chart of the same type and position, copies the data range and data label formatting from the original chart, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            const string outputPath = "ClonedChartDemo.xlsx";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a new workbook and add sample data
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sourceSheet = workbook.Worksheets[0];
                Cells cells = sourceSheet.Cells;

                // Header
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Value");

                // Data
                cells["A2"].PutValue("A");
                cells["A3"].PutValue("B");
                cells["A4"].PutValue("C");

                cells["B2"].PutValue(10);
                cells["B3"].PutValue(20);
                cells["B4"].PutValue(30);

                // ------------------------------------------------------------
                // 2. Add a chart to the source worksheet
                // ------------------------------------------------------------
                int chartIndex = sourceSheet.Charts.Add(ChartType.Column, 5, 0, 20, 7);
                Chart sourceChart = sourceSheet.Charts[chartIndex];

                // Set the data range for the chart
                sourceChart.NSeries.Add("B2:B4", true);
                sourceChart.NSeries.CategoryData = "A2:A4";

                // ------------------------------------------------------------
                // 3. Modify the data label shape (font color & size) of the first series
                // ------------------------------------------------------------
                if (sourceChart.NSeries.Count > 0)
                {
                    Series firstSeries = sourceChart.NSeries[0];

                    // Enable data labels by accessing the DataLabels object
                    DataLabels dataLabels = firstSeries.DataLabels;

                    // Change the font of the data labels
                    dataLabels.Font.Color = Color.Red;
                    dataLabels.Font.Size = 12;
                    dataLabels.Font.IsBold = true;

                    // Show the value inside the data label
                    dataLabels.ShowValue = true;
                }

                // ------------------------------------------------------------
                // 4. Insert a cloned chart into a new worksheet (manual copy)
                // ------------------------------------------------------------
                Worksheet targetSheet = workbook.Worksheets.Add("ClonedChartSheet");

                // Add a new chart with the same type and position
                int targetChartIndex = targetSheet.Charts.Add(sourceChart.Type, 5, 0, 20, 7);
                Chart insertedChart = targetSheet.Charts[targetChartIndex];

                // Copy data range settings
                insertedChart.NSeries.Add("B2:B4", true);
                insertedChart.NSeries.CategoryData = "A2:A4";

                // Copy data label formatting if present
                if (sourceChart.NSeries.Count > 0 && insertedChart.NSeries.Count > 0)
                {
                    Series srcSeries = sourceChart.NSeries[0];
                    Series tgtSeries = insertedChart.NSeries[0];

                    DataLabels srcLabels = srcSeries.DataLabels;
                    DataLabels tgtLabels = tgtSeries.DataLabels;

                    // Copy font properties
                    tgtLabels.Font.Color = srcLabels.Font.Color;
                    tgtLabels.Font.Size = srcLabels.Font.Size;
                    tgtLabels.Font.IsBold = srcLabels.Font.IsBold;

                    // Copy visibility of values
                    tgtLabels.ShowValue = srcLabels.ShowValue;
                }

                // Verify that the cloned chart retained the data label formatting
                if (insertedChart.NSeries.Count > 0)
                {
                    DataLabels insertedLabels = insertedChart.NSeries[0].DataLabels;
                    Console.WriteLine("Cloned chart data label font color: " + insertedLabels.Font.Color.Name);
                    Console.WriteLine("Cloned chart data label font size: " + insertedLabels.Font.Size);
                }

                // ------------------------------------------------------------
                // 5. Save the workbook
                // ------------------------------------------------------------
                // Ensure the directory for the output file exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
