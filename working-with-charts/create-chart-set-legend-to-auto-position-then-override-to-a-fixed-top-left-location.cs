// Title: Create a column chart and set the legend to automatic positioning, then move it to a fixed top‑left location with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set chart legend to automatic position then custom top left coordinates | How to override legend auto placement using XRatioToChart and YRatioToChart in Aspose.Cells | Create column chart with legend positioned at top left in .NET using Aspose.Cells | Set legend position auto and then specify exact location in Aspose.Cells chart | Aspose.Cells chart legend fixed location example C#
// Tags: chart legend auto positioning Aspose.Cells | override legend location with XRatioToChart Aspose.Cells | column chart generation Aspose.Cells .NET | export workbook to XLSX using Aspose.Cells | legend fixed coordinates Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsLegendPositionDemo
{
    // The sample creates a new Workbook, adds sample data, inserts a column chart, sets the legend to automatic positioning with SetPositionAuto(), then disables the auto mode by assigning XRatioToChart and YRatioToChart to 0, placing the legend at the top‑left corner, and finally saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // 2. Populate sample data for the chart
                worksheet.Cells["A1"].PutValue("Category");
                worksheet.Cells["B1"].PutValue("Value");
                worksheet.Cells["A2"].PutValue("A");
                worksheet.Cells["B2"].PutValue(10);
                worksheet.Cells["A3"].PutValue("B");
                worksheet.Cells["B3"].PutValue(20);
                worksheet.Cells["A4"].PutValue("C");
                worksheet.Cells["B4"].PutValue(30);

                // 3. Add a column chart to the worksheet
                // Parameters: chart type, upper‑left row, upper‑left column, lower‑right row, lower‑right column
                int chartIndex = worksheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                Chart chart = worksheet.Charts[chartIndex];

                // 4. Set the data source for the chart
                chart.NSeries.Add("B2:B4", true);          // Values
                chart.NSeries.CategoryData = "A2:A4";      // Categories

                // 5. Set legend to automatic positioning
                // The default behavior is automatic; explicitly call SetPositionAuto for clarity
                chart.Legend.SetPositionAuto();
                chart.Legend.Position = LegendPositionType.Right; // Any value is ignored while automatic

                Console.WriteLine("Legend set to automatic position.");

                // 6. Override automatic positioning with a fixed top‑left location
                // Disable automatic positioning by setting custom ratios
                chart.Legend.XRatioToChart = 0.0; // 0% from left
                chart.Legend.YRatioToChart = 0.0; // 0% from top

                Console.WriteLine("Legend overridden to fixed top‑left location (XRatio=0, YRatio=0).");

                // 7. Save the workbook to a file
                string outputPath = "ChartWithLegendPosition.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during processing
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
