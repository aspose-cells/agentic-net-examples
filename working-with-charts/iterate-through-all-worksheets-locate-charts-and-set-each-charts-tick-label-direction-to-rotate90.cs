// Title: Rotate Excel chart axis tick labels 90° for all worksheets using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells set chart tick label direction to Rotate90 across all sheets | How to change Excel chart axis label orientation to vertical with Aspose.Cells | Iterate worksheets and apply Rotate90 to chart tick labels in .NET | Aspose.Cells rotate category and value axis tick labels 90 degrees programmatically | Bulk update chart label direction in an Excel workbook using Aspose.Cells C#
// Tags: chart tick label rotation Aspose.Cells | axis label direction Rotate90 .NET | bulk update chart formatting Excel | category axis label orientation C# | value axis label orientation C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsChartTickLabelDirection
{
    // The example loads an existing workbook or creates a sample one, iterates through every worksheet and each chart, and sets both the Category (X) and Value (Y) axis tick label DirectionType to ChartTextDirectionType.Rotate90, then saves the modified file as an XLSX document.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath;
            string outputPath;

            if (args.Length >= 1 && File.Exists(args[0]))
            {
                inputPath = args[0];
                outputPath = Path.Combine(Path.GetDirectoryName(inputPath) ?? "", 
                                          Path.GetFileNameWithoutExtension(inputPath) + "_TickLabelRotate90.xlsx");
                Console.WriteLine($"Loading workbook from: {inputPath}");
            }
            else
            {
                // No valid input file supplied – create a sample workbook with a chart
                inputPath = null;
                outputPath = "Sample_TickLabelRotate90.xlsx";
                Console.WriteLine("No valid input file provided. Creating a sample workbook.");
            }

            Workbook workbook;

            if (inputPath != null)
            {
                try
                {
                    workbook = new Workbook(inputPath);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook: {ex.Message}");
                    return;
                }
            }
            else
            {
                // Create a simple workbook with sample data and a chart
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];
                ws.Name = "SampleData";

                // Populate sample data
                ws.Cells["A1"].PutValue("Category");
                ws.Cells["B1"].PutValue("Value");
                ws.Cells["A2"].PutValue("Alpha");
                ws.Cells["A3"].PutValue("Beta");
                ws.Cells["A4"].PutValue("Gamma");
                ws.Cells["B2"].PutValue(10);
                ws.Cells["B3"].PutValue(20);
                ws.Cells["B4"].PutValue(30);

                // Add a column chart
                int chartIdx = ws.Charts.Add(ChartType.Column, 5, 0, 20, 10);
                Chart chart = ws.Charts[chartIdx];
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";
                chart.Title.Text = "Sample Chart";
            }

            // Iterate through all worksheets
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                Console.WriteLine($"Processing worksheet: {sheet.Name}");

                // Iterate through all charts in the worksheet
                foreach (Chart chart in sheet.Charts)
                {
                    Console.WriteLine($"  Modifying chart: {chart.Name ?? "(unnamed)"} (Type: {chart.Type})");

                    try
                    {
                        // Set tick label direction for Category (X) axis
                        if (chart.CategoryAxis != null && chart.CategoryAxis.TickLabels != null)
                        {
                            chart.CategoryAxis.TickLabels.DirectionType = ChartTextDirectionType.Rotate90;
                            Console.WriteLine("    Category axis tick labels set to Rotate90.");
                        }

                        // Set tick label direction for Value (Y) axis
                        if (chart.ValueAxis != null && chart.ValueAxis.TickLabels != null)
                        {
                            chart.ValueAxis.TickLabels.DirectionType = ChartTextDirectionType.Rotate90;
                            Console.WriteLine("    Value axis tick labels set to Rotate90.");
                        }
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"    Error while modifying chart '{chart.Name}': {ex.Message}");
                    }
                }
            }

            // Save the modified workbook
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}
