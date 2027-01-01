// Title: Read polynomial trendline equation from an XLS chart using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells get polynomial trendline equation from Excel chart | Retrieve trendline equation from XLS file using Aspose.Cells .NET | How to display polynomial trendline equation in console with Aspose.Cells | Aspose.Cells calculate chart and read trendline DataLabels.Text in C# | Extract polynomial regression formula from chart series using Aspose.Cells
// Tags: polynomial trendline equation extraction Aspose.Cells | chart calculation for trendline labels Aspose.Cells | retrieve DataLabels.Text from trendline Aspose.Cells | read XLS chart series trendlines C# | enable trendline display equation Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The example loads an XLS workbook, iterates through charts on the first worksheet, finds the first polynomial trendline, sets its DisplayEquation flag, recalculates the chart, and reads the equation from the trendline's DataLabels.Text property, outputting the result to the console.
class Program
{
    [STAThread]
    static void Main(string[] args)
    {
        // Determine the XLS file path (command‑line argument or default)
        string filePath = "sample.xls";
        if (args.Length > 0)
        {
            filePath = args[0];
        }

        // Verify that the file exists before attempting to load it
        if (!File.Exists(filePath))
        {
            Console.WriteLine($"Error: File not found – {filePath}");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(filePath);

            // Assume the first worksheet contains the chart with the polynomial trendline
            Worksheet worksheet = workbook.Worksheets[0];

            if (worksheet.Charts.Count == 0)
            {
                Console.WriteLine("Information: No charts found in the first worksheet.");
                return;
            }

            // Search for a polynomial trendline in all charts
            foreach (Chart chart in worksheet.Charts)
            {
                foreach (Series series in chart.NSeries)
                {
                    for (int i = 0; i < series.TrendLines.Count; i++)
                    {
                        Trendline trendline = series.TrendLines[i];

                        // Check if the trendline type is Polynomial
                        if (trendline.Type == TrendlineType.Polynomial)
                        {
                            // Ensure the equation is displayed on the chart
                            trendline.DisplayEquation = true;

                            // Recalculate the chart so that data labels (including the equation) are generated
                            chart.Calculate();

                            // Retrieve the equation from the trendline's data label
                            string equation = trendline.DataLabels.Text;

                            if (string.IsNullOrWhiteSpace(equation))
                            {
                                equation = "Equation could not be retrieved.";
                            }

                            Console.WriteLine($"Polynomial Trendline Equation:\n{equation}");
                            return; // Exit after processing the first polynomial trendline
                        }
                    }
                }
            }

            // No polynomial trendline was found
            Console.WriteLine("Information: No polynomial trendline found in any chart.");
        }
        catch (Exception ex)
        {
            // Handle unexpected errors
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
