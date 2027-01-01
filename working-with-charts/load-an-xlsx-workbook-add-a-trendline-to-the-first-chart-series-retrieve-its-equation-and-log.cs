// Title: Add a linear trendline to the first series of an Excel chart and read its equation using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells add linear trendline to first chart series and get equation | How to display and retrieve trendline equation from an Excel chart with Aspose.Cells .NET | Programmatically add trendline to chart in XLSX using Aspose.Cells and read its label text | Aspose.Cells calculate chart after adding trendline to extract equation in C# | Retrieve trendline data label text from Excel workbook using Aspose.Cells API
// Tags: add linear trendline to chart series Aspose.Cells | show trendline equation on Excel chart using Aspose.Cells | read trendline data label text C# Aspose.Cells | recalculate chart after adding trendline Aspose.Cells | save modified XLSX workbook with updated chart Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace TrendlineExample
{
    // The example loads an XLSX workbook with Aspose.Cells, checks for a chart and series, adds a linear trendline to the first series, enables equation display, recalculates the chart, extracts the equation from the trendline's data label, writes it to the console, and saves the workbook to a new file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Get the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Ensure the worksheet contains at least one chart
                if (worksheet.Charts.Count == 0)
                {
                    Console.WriteLine("No charts found in the workbook.");
                    return;
                }

                // Access the first chart
                Chart chart = worksheet.Charts[0];

                // Ensure the chart has at least one series
                if (chart.NSeries.Count == 0)
                {
                    Console.WriteLine("The chart does not contain any series.");
                    return;
                }

                // Access the first series
                Series series = chart.NSeries[0];

                // Add a linear trendline to the series
                int trendlineIndex = series.TrendLines.Add(TrendlineType.Linear);
                Trendline trendline = series.TrendLines[trendlineIndex];

                // Configure the trendline to display its equation
                trendline.DisplayEquation = true;
                trendline.DisplayRSquared = false; // optional: hide R‑squared
                trendline.Name = "Linear Trendline";

                // Recalculate the chart so that data labels (including the equation) are generated
                chart.Calculate();

                // Retrieve the equation from the trendline's data label
                string equation = trendline.DataLabels.Text;

                // Log the equation
                Console.WriteLine($"Trendline equation: {equation}");

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Log any unexpected errors
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
