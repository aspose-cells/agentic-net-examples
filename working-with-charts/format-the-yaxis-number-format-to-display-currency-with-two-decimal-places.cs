// Title: How to format the Y‑axis of an Aspose.Cells chart as currency with two decimal places in C#
// Common Searches: Aspose.Cells C# set chart value axis tick label to currency format | C# change Y axis number format to $#,##0.00 in Excel chart using Aspose.Cells | How to display monetary values on a chart Y‑axis with Aspose.Cells .NET | Set currency number format for chart axis in Aspose.Cells workbook C# | Apply two‑decimal currency format to Excel chart axis with Aspose.Cells API
// Tags: Aspose.Cells chart value axis number format | C# set Y axis tick label format | currency number format $#,##0.00 Aspose.Cells | Excel chart axis formatting .NET | apply monetary format to chart axis

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsYAxisCurrencyFormat
{
    // The example loads or creates a workbook, adds a column chart with sample sales data, accesses the chart's value (Y) axis, and sets its TickLabels.NumberFormat to "$#,##0.00" so the axis displays currency with two decimal places, then saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output workbooks.
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            try
            {
                Workbook workbook;

                // Load existing workbook if present; otherwise create a new one with sample data.
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    Cells cells = ws.Cells;

                    // Sample data for a column chart.
                    cells["A1"].PutValue("Month");
                    cells["B1"].PutValue("Sales");
                    cells["A2"].PutValue("Jan");
                    cells["B2"].PutValue(1200.5);
                    cells["A3"].PutValue("Feb");
                    cells["B3"].PutValue(1500.75);
                    cells["A4"].PutValue("Mar");
                    cells["B4"].PutValue(1800.25);

                    // Add a column chart.
                    int chartIndex = ws.Charts.Add(ChartType.Column, 5, 0, 20, 10);
                    Chart chart = ws.Charts[chartIndex];
                    chart.NSeries.Add("B2:B4", true);
                    chart.NSeries.CategoryData = "A2:A4";

                    Console.WriteLine("Created a new workbook with sample data and a chart.");
                }

                // Ensure the worksheet contains at least one chart.
                Worksheet worksheet = workbook.Worksheets[0];
                if (worksheet.Charts.Count == 0)
                {
                    Console.WriteLine("No charts found in the worksheet. Exiting.");
                    return;
                }

                // Get the first chart and its value (Y) axis.
                Chart targetChart = worksheet.Charts[0];
                Axis valueAxis = targetChart.ValueAxis;

                // Set the Y‑axis number format to currency with two decimal places.
                // The NumberFormat property is available on TickLabels.
                valueAxis.TickLabels.NumberFormat = "$#,##0.00";

                Console.WriteLine("Y‑axis number format set to currency with two decimal places.");

                // Save the workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Output full exception details for debugging.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.ToString());
            }
        }
    }
}
