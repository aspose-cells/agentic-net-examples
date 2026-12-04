// Title: Rotate a chart legend 90° and keep legend entries transparent using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# rotate chart legend 90 degrees | how to keep legend entry background transparent after rotating legend Aspose.Cells | set legend rotation angle without changing fill color in Aspose.Cells chart | preserve transparent fill for legend entries when changing legend orientation .NET
// Tags: chart legend rotation Aspose.Cells .NET | transparent legend entry background Aspose.Cells | legend orientation change preserve fill C# | column chart legend customization Aspose.Cells | set legend rotation angle Excel chart C#

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsLegendRotationDemo
{
    // The example creates a workbook, adds a column chart, sets the legend rotation angle to 90 degrees, forces legend entry creation if needed, and iterates through each legend entry to maintain a transparent background before saving the file as an XLSX workbook.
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
                worksheet.Cells["A2"].PutValue("Q1");
                worksheet.Cells["A3"].PutValue("Q2");
                worksheet.Cells["A4"].PutValue("Q3");

                worksheet.Cells["B1"].PutValue("Series 1");
                worksheet.Cells["B2"].PutValue(30);
                worksheet.Cells["B3"].PutValue(50);
                worksheet.Cells["B4"].PutValue(70);

                // Add a column chart
                int chartIndex = worksheet.Charts.Add(ChartType.Column, 5, 0, 20, 10);
                Chart chart = worksheet.Charts[chartIndex];

                // Set the data source for the chart
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // Ensure the legend exists (it is created by default)
                Legend legend = chart.Legend;

                // Set the legend rotation angle to 90 degrees
                legend.RotationAngle = 90;

                // Preserve transparent fill for each legend entry
                // (If the legend entries collection is empty, add a dummy entry to demonstrate)
                if (legend.LegendEntries.Count == 0 && chart.NSeries.Count > 0)
                {
                    // Access the first series' legend entry to force creation
                    LegendEntry dummy = chart.NSeries[0].LegendEntry;
                }

                foreach (LegendEntry entry in legend.LegendEntries)
                {
                    // Keep the background mode transparent
                    entry.BackgroundMode = BackgroundMode.Transparent;
                }

                // Save the workbook
                string outputPath = "LegendRotationTransparentFill.xlsx";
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
