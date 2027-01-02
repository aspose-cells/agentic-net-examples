using System;
using System.IO;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

namespace DetectMergedCellsDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the input workbook. Change as needed or pass as a command‑line argument.
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";

            // Verify that the file exists; if not, create a simple workbook with merged cells for demo purposes.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"File \"{inputPath}\" not found. Creating a demo workbook with merged cells.");
                CreateDemoWorkbook(inputPath);
            }

            // Load the workbook.
            Workbook workbook;
            try
            {
                workbook = new Workbook(inputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook \"{inputPath}\": {ex.Message}");
                return;
            }

            // We'll process the first worksheet. Adjust if you need a different sheet.
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            Console.WriteLine($"Processing worksheet \"{worksheet.Name}\"...");

            // Iterate through all used cells.
            foreach (Cell cell in cells)
            {
                try
                {
                    // Determine if the cell belongs to a merged range.
                    if (cell.IsMerged)
                    {
                        // Get the merged range that this cell belongs to.
                        AsposeRange mergedRange = cell.GetMergedRange();

                        // Process only the top‑left cell of the merged range.
                        if (mergedRange.FirstRow == cell.Row && mergedRange.FirstColumn == cell.Column)
                        {
                            ProcessCell(cell, mergedRange);
                        }
                        // Skip non‑top‑left cells of the merged area.
                    }
                    else
                    {
                        // Normal (non‑merged) cell.
                        ProcessCell(cell, null);
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error processing cell {cell.Name}: {ex.Message}");
                }
            }

            Console.WriteLine("Processing completed.");
        }

        /// <summary>
        /// Handles the actual processing of a cell.
        /// For demonstration we simply write the address and value to the console.
        /// </summary>
        /// <param name="cell">The cell to process.</param>
        /// <param name="mergedRange">If the cell is the top‑left of a merged range, the range is supplied; otherwise null.</param>
        private static void ProcessCell(Cell cell, AsposeRange? mergedRange)
        {
            string address = cell.Name; // e.g., "B2"
            string value = cell.Value?.ToString() ?? string.Empty;

            if (mergedRange != null)
            {
                // Calculate the bottom‑right coordinates of the merged area.
                int endRow = mergedRange.FirstRow + mergedRange.RowCount - 1;
                int endColumn = mergedRange.FirstColumn + mergedRange.ColumnCount - 1;

                // Show the merged area dimensions (1‑based indices for readability).
                string mergedInfo = $"[Merged: {mergedRange.FirstRow + 1},{mergedRange.FirstColumn + 1} to {endRow + 1},{endColumn + 1}]";
                Console.WriteLine($"{address} {mergedInfo} = \"{value}\"");
            }
            else
            {
                Console.WriteLine($"{address} = \"{value}\"");
            }

            // Insert your custom logic here (e.g., data transformation, aggregation, etc.).
        }

        /// <summary>
        /// Creates a simple workbook with a few merged cells for demonstration purposes.
        /// </summary>
        /// <param name="path">File path where the workbook will be saved.</param>
        private static void CreateDemoWorkbook(string path)
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells cells = ws.Cells;

            // Normal cells
            cells["A1"].PutValue("Normal A1");
            cells["B1"].PutValue("Normal B1");

            // Merged range B2:D3 with a value
            AsposeRange merged = cells.CreateRange("B2", "D3");
            merged.Merge();
            merged[0, 0].PutValue("Merged B2:D3");

            // Another merged range A5:A7 (vertical merge)
            AsposeRange mergedVert = cells.CreateRange("A5", "A7");
            mergedVert.Merge();
            mergedVert[0, 0].PutValue("Merged A5:A7");

            try
            {
                wb.Save(path);
                Console.WriteLine($"Demo workbook created at \"{path}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save demo workbook: {ex.Message}");
            }
        }
    }
}