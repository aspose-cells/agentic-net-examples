// Title: Read a chart trendline equation from an XLS file and write it to a worksheet cell using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells get trendline equation from chart in an XLS workbook | How to write chart trendline formula into a worksheet cell with Aspose.Cells | Extract trendline data label text from first series of an Excel 97-2003 file using Aspose.Cells | Aspose.Cells calculate chart to display trendline equation and save to cell | Retrieve and store trendline equation in cell A10 of an XLS file using C#
// Tags: chart trendline equation extraction Aspose.Cells | write trendline equation to cell C# | Excel97To2003 workbook chart handling Aspose.Cells | enable trendline equation display Aspose.Cells | save modified workbook as Excel97To2003 format C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace TrendlineEquationExtractor
{
    // The example loads an input.xls workbook, accesses the first worksheet's first chart, enables the trendline equation display, recalculates the chart, reads the equation text from the trendline's data label, writes the text into cell A10, and saves the result as output.xls in Excel 97‑2003 format, with basic file existence checks and error handling.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputFile = "input.xls";
            const string outputFile = "output.xls";

            try
            {
                // Verify that the input file exists to avoid FileNotFoundException.
                if (!File.Exists(inputFile))
                {
                    Console.WriteLine($"Input file '{inputFile}' not found.");
                    return;
                }

                // Load the workbook.
                Workbook workbook = new Workbook(inputFile);

                // Assume the chart is on the first worksheet.
                Worksheet worksheet = workbook.Worksheets[0];

                // Ensure at least one chart exists.
                if (worksheet.Charts.Count == 0)
                {
                    Console.WriteLine("No charts found in the first worksheet.");
                    return;
                }

                // Get the first chart.
                Chart chart = worksheet.Charts[0];

                // Ensure the chart has at least one series.
                if (chart.NSeries.Count == 0)
                {
                    Console.WriteLine("The chart does not contain any series.");
                    return;
                }

                // Get the first series.
                Series series = chart.NSeries[0];

                // Ensure the series has at least one trendline.
                if (series.TrendLines.Count == 0)
                {
                    Console.WriteLine("The series does not contain any trendlines.");
                    return;
                }

                // Get the first trendline.
                Trendline trendline = series.TrendLines[0];

                // Display the equation on the chart.
                trendline.DisplayEquation = true;

                // Recalculate the chart to generate the equation label.
                chart.Calculate();

                // Retrieve the equation text from the trendline's data label.
                string equationText = trendline.DataLabels.Text;

                if (string.IsNullOrEmpty(equationText))
                {
                    Console.WriteLine("Failed to retrieve the trendline equation text.");
                }
                else
                {
                    Console.WriteLine($"Trendline equation: {equationText}");

                    // Store the equation text in cell A10.
                    worksheet.Cells["A10"].PutValue(equationText);
                }

                // Save the workbook in Excel 97-2003 format.
                workbook.Save(outputFile, SaveFormat.Excel97To2003);
                Console.WriteLine($"Workbook saved successfully to '{outputFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
