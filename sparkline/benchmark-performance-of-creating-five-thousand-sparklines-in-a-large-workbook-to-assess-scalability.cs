// Title: Benchmarking the creation of 5,000 line sparklines in a large Excel workbook with Aspose.Cells for .NET
// Common Searches: C# benchmark for adding 5000 sparklines using Aspose.Cells | measure time to generate thousands of line sparklines in an Excel file with Aspose.Cells | how to profile sparkline creation performance in Aspose.Cells .NET | Aspose.Cells performance test for sparkline groups in large worksheets | optimize sparkline generation speed in a workbook with Aspose.Cells C#
// Tags: Aspose.Cells sparkline creation benchmark | line sparkline group performance .NET | large worksheet sparkline scalability | C# stopwatch timing Aspose.Cells operations | bulk sparkline generation API usage

using System;
using System.Diagnostics;
using Aspose.Cells;
using Aspose.Cells.Charts;
using System.Drawing;

// The sample creates a new workbook, fills 5,000 rows with ten random numeric values each, defines a line‑type sparkline group, adds one sparkline per row using a dynamically built data range, measures the elapsed time with Stopwatch, outputs the duration, and saves the workbook as SparklineBenchmark.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Initialize a new workbook
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            const int totalRows = 5000;      // Number of sparklines to create
            const int dataColumns = 10;      // Number of data points per sparkline
            const int sparklineColumn = dataColumns + 2; // Column where sparklines will be placed (e.g., column L)

            // ------------------------------------------------------------
            // Step 1: Populate a large data range that each sparkline will use.
            // ------------------------------------------------------------
            Random rnd = new Random();
            for (int row = 0; row < totalRows; row++)
            {
                for (int col = 0; col < dataColumns; col++)
                {
                    // Fill with random double values between 0 and 100
                    cells[row, col].PutValue(rnd.NextDouble() * 100);
                }
            }

            // ------------------------------------------------------------
            // Step 2: Create a sparkline group (Line type) that will hold all sparklines.
            // ------------------------------------------------------------
            // Define the area where the sparkline cells will be placed.
            CellArea sparklineArea = new CellArea
            {
                StartRow = 0,
                EndRow = totalRows - 1,
                StartColumn = sparklineColumn,
                EndColumn = sparklineColumn
            };

            // Add a sparkline group to the worksheet.
            // Parameters: SparklineType, dataRange (not used per‑sparkline), plotByRows, location area.
            int groupIdx = sheet.SparklineGroups.Add(SparklineType.Line, "", false, sparklineArea);
            SparklineGroup group = sheet.SparklineGroups[groupIdx];

            // Optional: customize the group appearance (same for all sparklines)
            group.ShowHighPoint = true;
            group.ShowLowPoint = true;
            group.HighPointColor.Color = Color.Green;
            group.LowPointColor.Color = Color.Red;
            group.LineWeight = 0.75;

            // ------------------------------------------------------------
            // Step 3: Benchmark the creation of 5,000 individual sparklines.
            // ------------------------------------------------------------
            Stopwatch sw = Stopwatch.StartNew();

            for (int i = 0; i < totalRows; i++)
            {
                // Build the data range string for the current row, e.g., "A1:J1"
                string dataRange = $"A{i + 1}:{CellsHelper.ColumnIndexToName(dataColumns - 1)}{i + 1}";

                // Add a sparkline to the group.
                // Parameters: dataRange, row index for the sparkline cell, column index for the sparkline cell.
                group.Sparklines.Add(dataRange, i, sparklineColumn);
            }

            sw.Stop();

            Console.WriteLine($"Created {totalRows} sparklines in {sw.Elapsed.TotalSeconds:F3} seconds.");

            // ------------------------------------------------------------
            // Step 4: Save the workbook (optional, but useful for verification).
            // ------------------------------------------------------------
            string outPath = "SparklineBenchmark.xlsx";
            workbook.Save(outPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during the benchmark:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}
