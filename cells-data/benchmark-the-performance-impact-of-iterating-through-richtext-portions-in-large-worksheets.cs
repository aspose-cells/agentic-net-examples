// Title: Benchmarking rich‑text character iteration versus plain cell iteration in large Excel worksheets with Aspose.Cells for .NET
// Common Searches: measure performance of cell.Characters iteration in a 5000‑row Excel file using Aspose.Cells C# | compare execution time of plain cell value loop and rich‑text FontSetting access in Aspose.Cells | how long does iterating each character's FontSetting take on large worksheets with Aspose.Cells | Aspose.Cells benchmark for rich‑text runs traversal in .NET applications | C# code to profile rich‑text portion processing overhead in Excel workbooks
// Tags: rich-text character iteration performance Aspose.Cells | plain cell value loop benchmark C# | FontSetting access overhead Aspose.Cells | large worksheet processing Aspose.Cells | Excel rich-text runs traversal performance

using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using Aspose.Cells;

namespace RichTextIterationBenchmark
{
    // The sample creates (or loads) a workbook with 5,000 rows and 10 columns where each cell contains three differently colored text parts. It then benchmarks two scenarios: a plain loop that reads only the cell string value, and a rich‑text loop that accesses each character's FontSetting and color. Execution time is reported in ticks and milliseconds, allowing developers to assess the performance impact of iterating rich‑text portions in large worksheets using Aspose.Cells for .NET.
    class Program
    {
        // Configuration for the test workbook
        private const int RowCount = 5000;      // Number of rows (large worksheet)
        private const int ColumnCount = 10;     // Number of columns
        private const string WorkbookPath = "LargeRichTextWorkbook.xlsx";

        static void Main(string[] args)
        {
            try
            {
                // Ensure the Aspose.Cells license is set if you have one.
                // License license = new License();
                // license.SetLicense("Aspose.Cells.lic");

                // Step 1: Create or load a workbook with rich‑text cells
                if (!File.Exists(WorkbookPath))
                {
                    Console.WriteLine("Creating test workbook with rich‑text data...");
                    CreateRichTextWorkbook(WorkbookPath);
                    Console.WriteLine($"Workbook created and saved to '{WorkbookPath}'.");
                }
                else
                {
                    Console.WriteLine($"Loading existing workbook from '{WorkbookPath}'.");
                }

                // Load the workbook for benchmarking
                Workbook workbook = new Workbook(WorkbookPath);
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Step 2: Benchmark plain value iteration (no rich‑text processing)
                Console.WriteLine("\nBenchmark 1: Plain cell value iteration (no rich‑text processing)...");
                long plainIterationTicks = BenchmarkPlainIteration(cells);
                Console.WriteLine($"Elapsed (ticks): {plainIterationTicks}  |  Elapsed (ms): {TicksToMilliseconds(plainIterationTicks)}");

                // Step 3: Benchmark rich‑text portion iteration
                Console.WriteLine("\nBenchmark 2: Rich‑text portion iteration (access each character's FontSetting)...");
                long richTextIterationTicks = BenchmarkRichTextIteration(cells);
                Console.WriteLine($"Elapsed (ticks): {richTextIterationTicks}  |  Elapsed (ms): {TicksToMilliseconds(richTextIterationTicks)}");

                // Clean up
                workbook.Dispose();
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static void CreateRichTextWorkbook(string path)
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells cells = ws.Cells;

            for (int row = 0; row < RowCount; row++)
            {
                for (int col = 0; col < ColumnCount; col++)
                {
                    // Build a sample string with three identifiable parts
                    string part1 = $"A{row}_{col}";
                    string part2 = $"B{row}_{col}";
                    string part3 = $"C{row}_{col}";
                    string fullText = $"{part1} {part2} {part3}";

                    Cell cell = cells[row, col];
                    cell.PutValue(fullText);

                    // Apply distinct formatting to each part
                    // Part 1 (red)
                    cell.Characters(0, part1.Length).Font.Color = Color.Red;

                    // Part 2 (blue)
                    int part2Start = part1.Length + 1; // +1 for the space
                    cell.Characters(part2Start, part2.Length).Font.Color = Color.Blue;

                    // Part 3 (green)
                    int part3Start = part2Start + part2.Length + 1; // +1 for the second space
                    cell.Characters(part3Start, part3.Length).Font.Color = Color.Green;
                }
            }

            // Save the workbook
            wb.Save(path, SaveFormat.Xlsx);
            wb.Dispose();
        }

        /// <summary>
        /// Benchmarks iterating through all cells and reading only the plain string value.
        /// </summary>
        private static long BenchmarkPlainIteration(Cells cells)
        {
            Stopwatch sw = Stopwatch.StartNew();

            for (int row = 0; row < RowCount; row++)
            {
                for (int col = 0; col < ColumnCount; col++)
                {
                    // Access the string value; no rich‑text processing
                    string value = cells[row, col].StringValue;
                    // Prevent compiler optimizations by using the value
                    if (value == null) Console.Write(""); 
                }
            }

            sw.Stop();
            return sw.ElapsedTicks;
        }

        /// <summary>
        /// Benchmarks iterating through all cells and accessing each character's FontSetting.
        /// This forces Aspose.Cells to walk the rich‑text runs for every character.
        /// </summary>
        private static long BenchmarkRichTextIteration(Cells cells)
        {
            Stopwatch sw = Stopwatch.StartNew();

            for (int row = 0; row < RowCount; row++)
            {
                for (int col = 0; col < ColumnCount; col++)
                {
                    Cell cell = cells[row, col];
                    string text = cell.StringValue;

                    // Guard against empty cells (should not happen in this test)
                    if (string.IsNullOrEmpty(text))
                        continue;

                    // Iterate over each character and retrieve its FontSetting
                    for (int i = 0; i < text.Length; i++)
                    {
                        // Get FontSetting for a single character
                        FontSetting fs = cell.Characters(i, 1);
                        // Access a property to ensure the object is materialized
                        Color color = fs.Font.Color;
                        // Prevent optimizer removal
                        if (color.IsEmpty) Console.Write("");
                    }
                }
            }

            sw.Stop();
            return sw.ElapsedTicks;
        }

        /// <summary>
        /// Helper to convert Stopwatch ticks to milliseconds based on the current frequency.
        /// </summary>
        private static double TicksToMilliseconds(long ticks)
        {
            double tickFrequency = (double)Stopwatch.Frequency;
            return (ticks / tickFrequency) * 1000.0;
        }
    }
}
