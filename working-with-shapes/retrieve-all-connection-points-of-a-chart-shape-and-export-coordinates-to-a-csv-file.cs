using System;
using System.IO;
using System.Globalization;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace ChartConnectionPointsExporter
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Usage:
        ///   ChartConnectionPointsExporter.exe [inputWorkbookPath] [outputCsvPath]
        /// If no arguments are supplied, a sample workbook with a chart is created in memory.
        /// </summary>
        static void Main(string[] args)
        {
            try
            {
                Workbook workbook;
                string outputCsvPath = null;

                // Determine input workbook and output CSV paths
                if (args.Length >= 2)
                {
                    string inputWorkbookPath = args[0];
                    outputCsvPath = args[1];

                    if (!File.Exists(inputWorkbookPath))
                    {
                        Console.WriteLine($"Error: Input workbook file not found: {inputWorkbookPath}");
                        return;
                    }

                    Console.WriteLine($"Loading workbook from: {inputWorkbookPath}");
                    workbook = new Workbook(inputWorkbookPath);
                }
                else
                {
                    // No arguments – create a sample workbook with a chart
                    Console.WriteLine("No input arguments supplied. Creating a sample workbook with a chart.");
                    workbook = CreateSampleWorkbookWithChart(out outputCsvPath);
                    Console.WriteLine($"Sample workbook created in memory. CSV will be written to: {outputCsvPath}");
                }

                // Find the first chart shape in the workbook
                ChartShape chartShape = FindFirstChartShape(workbook);
                if (chartShape == null)
                {
                    Console.WriteLine("Error: No chart shape found in the workbook.");
                    return;
                }

                // Retrieve connection points
                float[][] connectionPoints = chartShape.GetConnectionPoints();
                if (connectionPoints == null || connectionPoints.Length == 0)
                {
                    Console.WriteLine("Warning: The chart shape does not expose any connection points.");
                    return;
                }

                // If outputCsvPath was not set (when args were supplied), derive it from the input workbook name
                if (string.IsNullOrEmpty(outputCsvPath))
                {
                    string workbookDir = Path.GetDirectoryName(args[0]) ?? Directory.GetCurrentDirectory();
                    string workbookName = Path.GetFileNameWithoutExtension(args[0]);
                    outputCsvPath = Path.Combine(workbookDir, $"{workbookName}_ChartConnectionPoints.csv");
                }

                // Export to CSV
                try
                {
                    ExportConnectionPointsToCsv(connectionPoints, outputCsvPath);
                    Console.WriteLine($"Successfully exported {connectionPoints.Length} connection points to: {outputCsvPath}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error exporting to CSV: {ex.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unhandled exception: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Creates a simple workbook with sample data and a chart.
        /// Returns the workbook and sets the output CSV path.
        /// </summary>
        private static Workbook CreateSampleWorkbookWithChart(out string csvPath)
        {
            // Create a new workbook
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Populate sample data
            ws.Cells["A1"].PutValue("Month");
            ws.Cells["B1"].PutValue("Sales");
            ws.Cells["A2"].PutValue("Jan");
            ws.Cells["B2"].PutValue(120);
            ws.Cells["A3"].PutValue("Feb");
            ws.Cells["B3"].PutValue(150);
            ws.Cells["A4"].PutValue("Mar");
            ws.Cells["B4"].PutValue(180);

            // Add a column chart
            int chartIndex = ws.Charts.Add(ChartType.Column, 5, 0, 20, 10);
            Chart chart = ws.Charts[chartIndex];
            chart.NSeries.Add("B2:B4", true);
            chart.NSeries.CategoryData = "A2:A4";
            chart.Title.Text = "Quarterly Sales";

            // Determine a default CSV path in the current directory
            string currentDir = Directory.GetCurrentDirectory();
            csvPath = Path.Combine(currentDir, "SampleChartConnectionPoints.csv");

            return wb;
        }

        /// <summary>
        /// Searches all worksheets for the first chart shape and returns it.
        /// </summary>
        private static ChartShape FindFirstChartShape(Workbook workbook)
        {
            foreach (Worksheet ws in workbook.Worksheets)
            {
                if (ws.Charts.Count > 0)
                {
                    // Take the first chart in the worksheet
                    Chart chart = ws.Charts[0];
                    // ChartObject returns the underlying shape representing the chart
                    ChartShape chartShape = chart.ChartObject;
                    if (chartShape != null)
                        return chartShape;
                }
            }
            return null;
        }

        /// <summary>
        /// Writes the connection points to a CSV file.
        /// Each line contains: X,Y
        /// </summary>
        private static void ExportConnectionPointsToCsv(float[][] points, string csvFilePath)
        {
            // Ensure the directory exists
            string directory = Path.GetDirectoryName(csvFilePath);
            if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                Directory.CreateDirectory(directory);

            using (var writer = new StreamWriter(csvFilePath, false, System.Text.Encoding.UTF8))
            {
                // Write header
                writer.WriteLine("X,Y");

                // Write each point using invariant culture to guarantee '.' as decimal separator
                foreach (float[] pt in points)
                {
                    if (pt == null || pt.Length < 2)
                        continue; // skip malformed entries

                    string line = string.Format(CultureInfo.InvariantCulture, "{0},{1}", pt[0], pt[1]);
                    writer.WriteLine(line);
                }
            }
        }
    }
}