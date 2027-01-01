// Title: Add an exponential trendline to a chart series in an existing XLS workbook and read its equation with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# add exponential trendline to existing Excel chart and get equation | How to retrieve trendline equation from an XLS file using Aspose.Cells .NET | Display exponential trendline equation on a chart series with Aspose.Cells for .NET | Force chart calculation after adding a trendline in Aspose.Cells C# | Convert XLS to XLSX while preserving chart trendline using Aspose.Cells
// Tags: exponential trendline insertion Aspose.Cells | trendline equation extraction Aspose.Cells | chart recalculation after trendline Aspose.Cells | XLS to XLSX conversion preserving chart Aspose.Cells | loading XLS workbook Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace TrendlineExample
{
    // The example loads an existing XLS workbook, accesses its first worksheet and chart, adds an exponential trendline to the first series, enables equation display, forces chart calculation, reads the equation text from the trendline's data label, prints it, and saves the workbook as an XLSX file to retain the visualized trendline.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed
            string inputPath = "input.xls";
            string outputPath = "output.xlsx";

            try
            {
                // Load the existing XLS workbook
                Workbook workbook = new Workbook(inputPath);

                // Ensure the workbook contains at least one worksheet
                if (workbook.Worksheets.Count == 0)
                {
                    Console.WriteLine("The workbook does not contain any worksheets.");
                    return;
                }

                // Use the first worksheet (or locate a specific one)
                Worksheet worksheet = workbook.Worksheets[0];

                // Ensure the worksheet contains at least one chart
                if (worksheet.Charts.Count == 0)
                {
                    Console.WriteLine("The worksheet does not contain any charts.");
                    return;
                }

                // Use the first chart in the worksheet
                Chart chart = worksheet.Charts[0];

                // Ensure the chart has at least one series
                if (chart.NSeries.Count == 0)
                {
                    Console.WriteLine("The chart does not contain any series.");
                    return;
                }

                // Get the first series of the chart
                Series series = chart.NSeries[0];

                // Add an exponential trendline to the series
                int trendlineIndex = series.TrendLines.Add(TrendlineType.Exponential);
                Trendline trendline = series.TrendLines[trendlineIndex];

                // Configure the trendline to display its equation
                trendline.DisplayEquation = true;
                // (Optional) also display R‑squared value
                trendline.DisplayRSquared = false;

                // Force chart calculation so that data labels (including the equation) are generated
                chart.Calculate();

                // Retrieve the equation text from the trendline's data label
                string equationText = trendline.DataLabels.Text;

                // Output the captured equation
                Console.WriteLine("Exponential Trendline Equation: " + equationText);

                // Save the workbook (as XLSX to preserve the trendline display)
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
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
