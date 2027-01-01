using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Timelines;

namespace TimelineFromCsv
{
    class Program
    {
        static void Main(string[] args)
        {
            // ------------------------------------------------------------
            // 1. Validate input arguments
            // ------------------------------------------------------------
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: TimelineFromCsv <path-to-csv-file>");
                return;
            }

            string csvPath = args[0];

            if (!File.Exists(csvPath))
            {
                Console.WriteLine($"Error: CSV file not found at '{csvPath}'.");
                return;
            }

            try
            {
                // ------------------------------------------------------------
                // 2. Load CSV into a Workbook
                // ------------------------------------------------------------
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Csv);
                Workbook workbook = new Workbook(csvPath, loadOptions);
                Worksheet sheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // 3. Create a PivotTable based on the CSV data
                // ------------------------------------------------------------
                int maxRow = sheet.Cells.MaxDataRow;       // zero‑based index of last row with data
                int maxCol = sheet.Cells.MaxDataColumn;    // zero‑based index of last column with data
                string sourceRange = $"A1:{CellIndexToName(maxRow, maxCol)}";

                // Use the non‑obsolete overload; Add returns a PivotTable in newer API versions
                PivotTableCreateOptions options = new PivotTableCreateOptions
                {
                    IsXlsClassic = true   // preserve classic behavior
                };
                PivotTable pivot = sheet.PivotTables.Add(sourceRange, 3, 3, options); // D3 (zero‑based)

                // Assume the CSV has columns named "Event" and "Date".
                pivot.AddFieldToArea(PivotFieldType.Row, "Date");
                pivot.AddFieldToArea(PivotFieldType.Data, "Event");

                // Set aggregation to Count
                if (pivot.DataFields.Count > 0)
                {
                    pivot.DataFields[0].Function = ConsolidationFunction.Count;
                }

                // Refresh pivot data using the updated API
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // ------------------------------------------------------------
                // 4. Add a Timeline control linked to the PivotTable
                // ------------------------------------------------------------
                int timelineIndex = sheet.Timelines.Add(pivot, 0, 0, "Date");
                Timeline timeline = sheet.Timelines[timelineIndex];

                // Optional: customize the timeline appearance.
                timeline.ShowHeader = true;
                timeline.ShowSelectionLabel = true;   // replaces obsolete ShowSelection
                timeline.ShowTimeLevel = true;        // replaces obsolete ShowFilter

                // ------------------------------------------------------------
                // 5. Save the workbook as an Excel file
                // ------------------------------------------------------------
                string outputDir = Path.GetDirectoryName(csvPath) ?? Environment.CurrentDirectory;
                string outputPath = Path.Combine(outputDir, "TimelineDemo.xlsx");

                // Ensure the output directory exists
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Success! Timeline workbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the CSV: {ex.Message}");
            }
        }

        /// <summary>
        /// Converts zero‑based row and column indexes to an Excel cell name (e.g., (0,0) => "A1").
        /// </summary>
        private static string CellIndexToName(int rowIndex, int columnIndex)
        {
            // Convert column index to letters.
            string columnName = "";
            int dividend = columnIndex + 1;
            while (dividend > 0)
            {
                int modulo = (dividend - 1) % 26;
                columnName = Convert.ToChar('A' + modulo) + columnName;
                dividend = (dividend - modulo) / 26;
            }

            // Row index is zero‑based; Excel rows start at 1.
            int rowNumber = rowIndex + 1;
            return $"{columnName}{rowNumber}";
        }
    }
}