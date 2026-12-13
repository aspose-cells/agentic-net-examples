// Title: C# example: Log worksheet chart series and point indices to a text file using Aspose.Cells
// Common Searches: C# Aspose.Cells write chart series index and point numbers to a log file | How to export Excel chart point indices to a text file with Aspose.Cells .NET | Iterate over all charts in a workbook and record series and point positions using Aspose.Cells | Save chart data point positions from an .xlsx workbook to a .txt file in C# | Aspose.Cells chart metadata extraction to text for later analysis
// Tags: Aspose.Cells chart series iteration C# | export chart point indices Aspose.Cells | log worksheet chart metadata to text file | C# write Excel chart data to log | Aspose.Cells workbook chart traversal

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The sample program takes an input .xlsx workbook and an output .txt path, loads the workbook with Aspose.Cells for .NET, iterates through each worksheet and each chart, identifies each series, and writes the worksheet name, chart identifier, series index, and every point index to the specified text file for later analysis.
class Program
{
    static void Main(string[] args)
    {
        // Expect two arguments: input workbook path and output log file path
        if (args.Length < 2)
        {
            Console.WriteLine("Usage: Program.exe <inputWorkbook.xlsx> <outputLog.txt>");
            return;
        }

        string inputWorkbookPath = args[0];
        string outputLogPath = args[1];

        // Verify that the input workbook exists
        if (!File.Exists(inputWorkbookPath))
        {
            Console.WriteLine($"Error: Input workbook not found at '{inputWorkbookPath}'.");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputWorkbookPath);

            // Prepare the log file (overwrite if it exists)
            using (StreamWriter logWriter = new StreamWriter(outputLogPath, false))
            {
                // Iterate through all worksheets
                foreach (Worksheet worksheet in workbook.Worksheets)
                {
                    // Iterate through all charts in the worksheet
                    foreach (Chart chart in worksheet.Charts)
                    {
                        // Determine a chart identifier (title text if available)
                        string chartId = !string.IsNullOrEmpty(chart.Title?.Text) ? chart.Title.Text : $"Chart_{chart.GetHashCode()}";

                        // Iterate through all series of the chart
                        for (int seriesIdx = 0; seriesIdx < chart.NSeries.Count; seriesIdx++)
                        {
                            Series series = chart.NSeries[seriesIdx];

                            // Log information for each series (no direct IsSecondaryAxis property in current API)
                            logWriter.WriteLine($"Worksheet: \"{worksheet.Name}\", Chart: \"{chartId}\", Series Index: {seriesIdx}");

                            // Log each point index within the series
                            for (int pointIdx = 0; pointIdx < series.Points.Count; pointIdx++)
                            {
                                logWriter.WriteLine($"  Point Index: {pointIdx}");
                            }
                        }
                    }
                }
            }

            Console.WriteLine($"Series point indices have been logged to '{outputLogPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An exception occurred: {ex.Message}");
        }
    }
}
