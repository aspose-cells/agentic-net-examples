// Title: Save an XLSX workbook with a chart label while preserving all chart controls using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells save workbook with chart label and keep chart controls | preserve chart shapes when exporting to XLSX using Aspose.Cells .NET | add label to chart in Aspose.Cells and save without losing controls | Aspose.Cells .NET example for saving modified chart to XLSX | how to keep chart objects after adding a label with Aspose.Cells C#
// Tags: Aspose.Cells chart label insertion C# | XLSX workbook save preserving chart controls Aspose.Cells | chart shape retention Aspose.Cells .NET | modify chart objects Aspose.Cells | export chart with annotations Aspose.Cells

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace AsposeCellsChartControlPreserve
{
    // Loads an existing XLSX file, adds a label shape to the first chart, and saves the workbook as a new XLSX file while automatically preserving all chart controls.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source workbook (replace with your actual file path)
            string inputPath = "input.xlsx";

            // Path for the output workbook
            string outputPath = "output_preserved_chart_controls.xlsx";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file not found at '{inputPath}'.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Worksheet sheet = workbook.Worksheets[0];

                // Ensure there is at least one chart
                if (sheet.Charts.Count == 0)
                {
                    Console.WriteLine("No charts found in the first worksheet. Adding a sample chart.");

                    // Sample data for a chart
                    sheet.Cells["A1"].PutValue("Category");
                    sheet.Cells["A2"].PutValue("A");
                    sheet.Cells["A3"].PutValue("B");
                    sheet.Cells["A4"].PutValue("C");
                    sheet.Cells["B1"].PutValue("Value");
                    sheet.Cells["B2"].PutValue(10);
                    sheet.Cells["B3"].PutValue(20);
                    sheet.Cells["B4"].PutValue(30);

                    // Add a column chart
                    int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 10);
                    Chart chart = sheet.Charts[chartIndex];
                    chart.SetChartDataRange("A1:B4", true);
                }

                // Add a label to the first chart
                Chart targetChart = sheet.Charts[0];
                Label chartLabel = targetChart.Shapes.AddLabelInChart(500, 500, 800, 2000);
                chartLabel.Text = "Sample Chart Label";
                chartLabel.Font.Color = Color.Blue;
                chartLabel.Font.Size = 12;
                chartLabel.Font.IsBold = true;

                // Save the workbook (chart controls are preserved by default)
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
