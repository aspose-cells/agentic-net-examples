using System;
using System.IO;
using Aspose.Cells;

namespace CountNonEmptyCellsInRange
{
    class Program
    {
        /// <summary>
        /// Counts the total number of non‑empty cells in a specified range of the first worksheet.
        /// </summary>
        /// <param name="args">
        /// Optional command‑line arguments:
        /// args[0] – path to an existing Excel file (any format supported by Aspose.Cells).
        /// args[1] – range address in A1 notation (e.g., "A1:C10").
        /// If arguments are omitted, a sample workbook is created in‑memory and the range "A1:C5" is used.
        /// </param>
        static void Main(string[] args)
        {
            try
            {
                // Determine workbook source
                Workbook workbook;
                string workbookPath = null; // Will remain null if no file is supplied

                if (args.Length > 0 && File.Exists(args[0]))
                {
                    workbookPath = args[0];
                    workbook = new Workbook(workbookPath);
                    Console.WriteLine($"Loaded workbook from \"{workbookPath}\".");
                }
                else
                {
                    // Create a sample workbook with some data
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    sheet.Name = "SampleSheet";

                    // Populate sample data (some cells empty, some filled)
                    sheet.Cells["A1"].PutValue("Header1");
                    sheet.Cells["B1"].PutValue("Header2");
                    sheet.Cells["C1"].PutValue("Header3");

                    sheet.Cells["A2"].PutValue(123);
                    sheet.Cells["B2"].PutValue("Text");
                    // C2 left empty

                    sheet.Cells["A3"].PutValue(DateTime.Now);
                    // B3 and C3 left empty

                    sheet.Cells["A4"].PutValue("Another");
                    sheet.Cells["B4"].PutValue(45.67);
                    sheet.Cells["C4"].PutValue(true);

                    // D column left completely empty to demonstrate range limits
                    Console.WriteLine("Created an in‑memory sample workbook.");
                }

                // Determine the range to evaluate
                string rangeAddress = (args.Length > 1) ? args[1] : "A1:C5";
                Worksheet targetSheet = workbook.Worksheets[0];

                // Fully qualify Aspose.Cells.Range to avoid ambiguity with System.Range
                Aspose.Cells.Range range = targetSheet.Cells.CreateRange(rangeAddress);

                // Validate that the range is within the worksheet bounds
                if (range.FirstRow < 0 || range.FirstColumn < 0 ||
                    range.FirstRow + range.RowCount > targetSheet.Cells.MaxDataRow + 1 ||
                    range.FirstColumn + range.ColumnCount > targetSheet.Cells.MaxDataColumn + 1)
                {
                    Console.WriteLine($"Warning: Specified range \"{rangeAddress}\" exceeds the used area of the sheet. " +
                                      "Empty cells outside the used area will be counted as empty, which is expected.");
                }

                // Count non‑empty cells (a cell is considered non‑empty if its Value is not null)
                int nonEmptyCount = 0;
                foreach (Cell cell in range)
                {
                    if (cell.Value != null)
                    {
                        nonEmptyCount++;
                    }
                }

                Console.WriteLine($"Range \"{rangeAddress}\" contains {nonEmptyCount} non‑empty cell(s).");

                // Optional: Save the workbook to verify the data (only if a file path was supplied)
                if (!string.IsNullOrEmpty(workbookPath))
                {
                    string outPath = Path.Combine(
                        Path.GetDirectoryName(workbookPath) ?? ".",
                        $"Processed_{Path.GetFileName(workbookPath)}");
                    workbook.Save(outPath);
                    Console.WriteLine($"Workbook saved after processing to \"{outPath}\".");
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}