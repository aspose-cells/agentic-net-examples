// Title: Convert an Excel workbook to CSV and generate a worksheet summary statistics file using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export first worksheet to CSV with comma delimiter | How to create a summary statistics text file from an Excel sheet using Aspose.Cells | Save Excel workbook as CSV and calculate numeric totals with Aspose.Cells .NET | Generate per‑column numeric aggregates while converting Excel to CSV in C# | Command‑line tool to convert Excel to CSV and output summary report using Aspose.Cells
// Tags: Aspose.Cells TxtSaveOptions CSV conversion | Excel worksheet numeric summary Aspose.Cells | C# per‑column numeric aggregation | generate summary report from Excel data .NET | command‑line Excel to CSV utility Aspose.Cells

using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using Aspose.Cells;

namespace WorkbookToCsvWithSummary
{
    // The example loads an Excel workbook, saves the first worksheet as a UTF‑8 CSV file using TxtSaveOptions with a comma separator, then scans all populated cells to compute total rows, total columns, non‑empty cell count, numeric cell count, sum and average of numeric values, and per‑column numeric counts, sums, and averages. The calculated metrics are written to a separate UTF‑8 text file (named *_summary.txt*) in the chosen output directory.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args.Length < 1 || args.Length > 2)
                {
                    Console.WriteLine("Usage: WorkbookToCsvWithSummary <inputWorkbookPath> [outputDirectory]");
                    return;
                }

                string inputPath = args[0];
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                    return;
                }

                string outputDir = args.Length == 2 ? args[1] : Path.GetDirectoryName(Path.GetFullPath(inputPath));
                if (!Directory.Exists(outputDir))
                {
                    Console.WriteLine($"Output directory \"{outputDir}\" does not exist. Creating it.");
                    Directory.CreateDirectory(outputDir);
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Worksheet sheet = workbook.Worksheets[0]; // Process first worksheet only

                // Prepare CSV output path
                string csvFileName = Path.GetFileNameWithoutExtension(inputPath) + ".csv";
                string csvPath = Path.Combine(outputDir, csvFileName);

                // Save as CSV using TxtSaveOptions with comma separator
                TxtSaveOptions csvOptions = new TxtSaveOptions
                {
                    Separator = ',',               // Use comma as delimiter
                    Encoding = System.Text.Encoding.UTF8,
                    ExportAllSheets = false,      // Export only the active sheet
                    KeepSeparatorsForBlankRow = false,
                    TrimLeadingBlankRowAndColumn = true
                };
                workbook.Save(csvPath, csvOptions);
                Console.WriteLine($"Workbook saved as CSV to \"{csvPath}\".");

                // Generate summary statistics
                SummaryStatistics stats = ComputeSummary(sheet);
                string summaryPath = Path.Combine(outputDir, Path.GetFileNameWithoutExtension(inputPath) + "_summary.txt");
                WriteSummary(stats, summaryPath);
                Console.WriteLine($"Summary statistics written to \"{summaryPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        private class SummaryStatistics
        {
            public int TotalRows { get; set; }
            public int TotalColumns { get; set; }
            public int NonEmptyCellCount { get; set; }
            public int NumericCellCount { get; set; }
            public double NumericSum { get; set; }
            public double NumericAverage => NumericCellCount == 0 ? 0 : NumericSum / NumericCellCount;
            public Dictionary<int, ColumnStats> PerColumnStats { get; } = new Dictionary<int, ColumnStats>();
        }

        /// <summary>
        /// Statistics for a single column.
        /// </summary>
        private class ColumnStats
        {
            public int NumericCount { get; set; }
            public double Sum { get; set; }
            public double Average => NumericCount == 0 ? 0 : Sum / NumericCount;
        }

        /// <summary>
        /// Computes summary statistics for the given worksheet.
        /// </summary>
        private static SummaryStatistics ComputeSummary(Worksheet sheet)
        {
            SummaryStatistics stats = new SummaryStatistics();

            Cells cells = sheet.Cells;
            int maxRow = cells.MaxDataRow;      // Zero‑based index of last row with data
            int maxCol = cells.MaxDataColumn;   // Zero‑based index of last column with data

            stats.TotalRows = maxRow + 1;
            stats.TotalColumns = maxCol + 1;

            for (int row = 0; row <= maxRow; row++)
            {
                for (int col = 0; col <= maxCol; col++)
                {
                    Cell cell = cells[row, col];
                    if (cell == null || cell.Type == CellValueType.IsNull)
                        continue;

                    stats.NonEmptyCellCount++;

                    if (cell.Type == CellValueType.IsNumeric)
                    {
                        double val = cell.DoubleValue;
                        stats.NumericCellCount++;
                        stats.NumericSum += val;

                        if (!stats.PerColumnStats.TryGetValue(col, out ColumnStats colStat))
                        {
                            colStat = new ColumnStats();
                            stats.PerColumnStats[col] = colStat;
                        }

                        colStat.NumericCount++;
                        colStat.Sum += val;
                    }
                }
            }

            return stats;
        }

        /// <summary>
        /// Writes the computed statistics to a text file.
        /// </summary>
        private static void WriteSummary(SummaryStatistics stats, string filePath)
        {
            using (StreamWriter writer = new StreamWriter(filePath, false, System.Text.Encoding.UTF8))
            {
                writer.WriteLine("=== Worksheet Summary Statistics ===");
                writer.WriteLine($"Total Rows (including empty trailing rows): {stats.TotalRows}");
                writer.WriteLine($"Total Columns (including empty trailing columns): {stats.TotalColumns}");
                writer.WriteLine($"Non‑empty Cells: {stats.NonEmptyCellCount}");
                writer.WriteLine($"Numeric Cells: {stats.NumericCellCount}");
                writer.WriteLine($"Sum of Numeric Values: {stats.NumericSum.ToString(CultureInfo.InvariantCulture)}");
                writer.WriteLine($"Average of Numeric Values: {stats.NumericAverage.ToString(CultureInfo.InvariantCulture)}");
                writer.WriteLine();
                writer.WriteLine("--- Per‑Column Numeric Statistics ---");
                writer.WriteLine("ColumnIndex\tNumericCount\tSum\tAverage");
                foreach (var kvp in stats.PerColumnStats)
                {
                    int colIndex = kvp.Key;
                    ColumnStats colStat = kvp.Value;
                    writer.WriteLine($"{colIndex}\t{colStat.NumericCount}\t{colStat.Sum.ToString(CultureInfo.InvariantCulture)}\t{colStat.Average.ToString(CultureInfo.InvariantCulture)}");
                }
            }
        }
    }
}
