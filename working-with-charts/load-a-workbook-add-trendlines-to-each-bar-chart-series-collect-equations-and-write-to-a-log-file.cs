// Title: Add linear trendlines to bar and column charts in an Excel workbook and log their equations using Aspose.Cells for .NET
// Common Searches: how to add a linear trendline to each series of a bar chart using Aspose.Cells C# | extract trendline equation from Aspose.Cells chart series and write to a log file | C# code to iterate worksheets and charts, add trendlines, and save equations | filter column and bar chart types in Aspose.Cells before applying trendlines | generate a text report of trendline equations from Excel charts with Aspose.Cells
// Tags: apply trendline to chart series Aspose.Cells | capture trendline equation C# | export trendline data to text log | detect bar and column chart types Aspose.Cells | enumerate worksheets and charts Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace TrendlineEquationLogger
{
    // The example loads an Excel workbook with Aspose.Cells, walks through every worksheet and its charts, selects bar and column chart types, adds a linear trendline to each series, enables equation display, extracts the equation text, and writes a detailed log file that includes worksheet, chart, and series identifiers along with the captured equations or any errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: TrendlineEquationLogger <inputWorkbookPath> <outputLogPath>");
                return;
            }

            string inputPath = args[0];
            string logPath = args[1];

            // Verify that the input workbook exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input workbook not found at '{inputPath}'.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Prepare a list to hold log entries
                List<string> logEntries = new List<string>();
                logEntries.Add($"Log generated on {DateTime.Now}");
                logEntries.Add($"Source workbook: {Path.GetFullPath(inputPath)}");
                logEntries.Add(string.Empty);

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Iterate through all charts in the worksheet
                    foreach (Chart chart in sheet.Charts)
                    {
                        // Determine if the chart is a bar/column type (i.e., supports trendlines)
                        bool isBarChart = chart.Type == ChartType.Column ||
                                          chart.Type == ChartType.ColumnStacked ||
                                          chart.Type == ChartType.Bar ||
                                          chart.Type == ChartType.BarStacked;

                        if (!isBarChart)
                            continue; // Skip non‑bar charts

                        // Use chart name if available; otherwise generate a simple identifier
                        string chartIdentifier = !string.IsNullOrEmpty(chart.Name)
                            ? chart.Name
                            : $"Chart_{sheet.Charts.IndexOf(chart)}";

                        // Process each series in the chart
                        for (int s = 0; s < chart.NSeries.Count; s++)
                        {
                            Series series = chart.NSeries[s];
                            string seriesIdentifier = !string.IsNullOrEmpty(series.Name)
                                ? series.Name
                                : $"Series_{s}";

                            try
                            {
                                // Add a linear trendline to the series
                                int trendlineIdx = series.TrendLines.Add(TrendlineType.Linear);
                                Trendline trendline = series.TrendLines[trendlineIdx];

                                // Configure the trendline to display its equation
                                trendline.DisplayEquation = true;
                                trendline.DisplayRSquared = false; // optional: hide R²
                                trendline.IsNameAuto = false; // keep default name

                                // Retrieve the equation from the trendline's data label
                                string equation = trendline.DataLabels.Text?.Trim();
                                if (string.IsNullOrEmpty(equation))
                                    equation = "(equation not available)";

                                // Record the information
                                logEntries.Add($"Worksheet: {sheet.Name}");
                                logEntries.Add($"  Chart: {chartIdentifier}");
                                logEntries.Add($"    Series: {seriesIdentifier}");
                                logEntries.Add($"      Trendline Equation: {equation}");
                                logEntries.Add(string.Empty);
                            }
                            catch (Exception exSeries)
                            {
                                // Log series‑level errors but continue processing other series
                                logEntries.Add($"Worksheet: {sheet.Name}");
                                logEntries.Add($"  Chart: {chartIdentifier}");
                                logEntries.Add($"    Series: {seriesIdentifier}");
                                logEntries.Add($"      Error adding trendline: {exSeries.Message}");
                                logEntries.Add(string.Empty);
                            }
                        }
                    }
                }

                // Ensure the directory for the log file exists
                string logDir = Path.GetDirectoryName(Path.GetFullPath(logPath));
                if (!string.IsNullOrEmpty(logDir) && !Directory.Exists(logDir))
                {
                    Directory.CreateDirectory(logDir);
                }

                // Write all log entries to the file
                File.WriteAllLines(logPath, logEntries);
                Console.WriteLine($"Trendline equations have been written to '{logPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
