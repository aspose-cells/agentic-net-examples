// Title: C# example to extract a polynomial trendline equation from a scatter chart in an XLSX workbook using Aspose.Cells
// Common Searches: Aspose.Cells C# read polynomial trendline equation from Excel scatter chart | How to get trendline equation text from a chart with Aspose.Cells .NET | Extract polynomial regression formula from an XLSX scatter chart using Aspose.Cells | Retrieve data label of polynomial trendline in a C# Aspose.Cells workbook | Display Excel chart trendline equation in console with Aspose.Cells
// Tags: Aspose.Cells extract trendline equation | C# polynomial trendline from scatter chart | Excel scatter chart trendline retrieval Aspose | Aspose.Cells chart calculation for trendline | load XLSX workbook Aspose.Cells C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace TrendlineEquationExtractor
{
    // The program loads an XLSX workbook, finds the first scatter chart, locates a polynomial trendline on the first series, enables its equation display, forces chart recalculation, extracts the equation text from the trendline's data label, and writes the equation to the console.
    class Program
    {
        /// <param name="args">
        /// Optional command‑line argument: full path to the XLSX file.
        /// If omitted, the program will look for a file named "input.xlsx"
        /// in the same directory as the executable.
        /// </param>
        [STAThread]
        static void Main(string[] args)
        {
            // ------------------------------------------------------------
            // 1. Determine the workbook file to open.
            // ------------------------------------------------------------
            string workbookPath = args.Length > 0 ? args[0] : "input.xlsx";

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"The workbook file was not found:\n{Path.GetFullPath(workbookPath)}");
                return;
            }

            try
            {
                // ------------------------------------------------------------
                // 2. Load the workbook.
                // ------------------------------------------------------------
                Workbook workbook = new Workbook(workbookPath);

                // ------------------------------------------------------------
                // 3. Locate the first worksheet that contains at least one chart.
                // ------------------------------------------------------------
                Worksheet chartSheet = null;
                Chart chart = null;

                foreach (Worksheet ws in workbook.Worksheets)
                {
                    if (ws.Charts.Count > 0)
                    {
                        chartSheet = ws;
                        chart = ws.Charts[0]; // take the first chart
                        break;
                    }
                }

                if (chart == null)
                {
                    Console.WriteLine("No chart was found in the workbook.");
                    return;
                }

                // ------------------------------------------------------------
                // 4. Verify that the chart is a Scatter chart (required for X‑Y data).
                // ------------------------------------------------------------
                if (chart.Type != ChartType.Scatter)
                {
                    Console.WriteLine($"The first chart is not a scatter chart. Detected type: {chart.Type}");
                    return;
                }

                // ------------------------------------------------------------
                // 5. Ensure the chart has at least one series.
                // ------------------------------------------------------------
                if (chart.NSeries.Count == 0)
                {
                    Console.WriteLine("The scatter chart does not contain any series.");
                    return;
                }

                // ------------------------------------------------------------
                // 6. Search for a polynomial trendline in the first series.
                // ------------------------------------------------------------
                Series series = chart.NSeries[0];
                Trendline polynomialTrendline = null;

                foreach (Trendline tl in series.TrendLines)
                {
                    if (tl.Type == TrendlineType.Polynomial)
                    {
                        polynomialTrendline = tl;
                        break;
                    }
                }

                if (polynomialTrendline == null)
                {
                    Console.WriteLine("No polynomial trendline was found on the first series of the scatter chart.");
                    return;
                }

                // ------------------------------------------------------------
                // 7. Make sure the equation is displayed (this also turns on data labels).
                // ------------------------------------------------------------
                polynomialTrendline.DisplayEquation = true;

                // ------------------------------------------------------------
                // 8. Force chart calculation so that data labels (including the equation) are up‑to‑date.
                // ------------------------------------------------------------
                chart.Calculate();

                // ------------------------------------------------------------
                // 9. Retrieve the equation text from the trendline's data label.
                // ------------------------------------------------------------
                string equationText = polynomialTrendline.DataLabels.Text?.Trim();

                if (string.IsNullOrEmpty(equationText))
                {
                    Console.WriteLine("The polynomial trendline exists but its equation could not be retrieved.");
                    return;
                }

                // Some versions concatenate the R‑squared value after a line break.
                // Keep only the first line which contains the equation.
                string[] lines = equationText.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
                string equationOnly = lines.Length > 0 ? lines[0] : equationText;

                // ------------------------------------------------------------
                // 10. Show the equation to the user.
                // ------------------------------------------------------------
                Console.WriteLine($"Polynomial Trendline Equation:\n{equationOnly}");
            }
            catch (Exception ex)
            {
                // ------------------------------------------------------------
                // 11. Any unexpected exception is reported to the user.
                // ------------------------------------------------------------
                Console.WriteLine($"An error occurred while processing the workbook:\n{ex.Message}");
            }
        }
    }
}
