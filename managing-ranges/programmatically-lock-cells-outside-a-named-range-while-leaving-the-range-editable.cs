using System;
using System.IO;
using Aspose.Cells;

namespace LockCellsOutsideNamedRange
{
    class Program
    {
        /// <summary>
        /// Locks all cells in the first worksheet except those that belong to a specified named range.
        /// The named range remains editable after the worksheet is protected.
        /// </summary>
        /// <param name="args">
        /// args[0] - Path to the source Excel file (required)
        /// args[1] - Name of the named range to keep editable (required)
        /// args[2] - Path for the output Excel file (optional, defaults to "output.xlsx")
        /// </param>
        static void Main(string[] args)
        {
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: LockCellsOutsideNamedRange <inputFile> <namedRange> [outputFile]");
                return;
            }

            string inputPath = args[0];
            string rangeName = args[1];
            string outputPath = args.Length >= 3 ? args[2] : "output.xlsx";

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                if (workbook.Worksheets.Count == 0)
                {
                    Console.WriteLine("Error: The workbook does not contain any worksheets.");
                    return;
                }

                // Work with the first worksheet (adjust as needed)
                Worksheet worksheet = workbook.Worksheets[0];

                // Retrieve the named range from the workbook's global names collection
                Name namedRange = workbook.Worksheets.Names[rangeName];
                if (namedRange == null)
                {
                    Console.WriteLine($"Error: Named range \"{rangeName}\" was not found in the workbook.");
                    return;
                }

                // Create a Range object from the named range's reference (e.g., "A2:B5")
                // RefersTo may contain an "=" sign; remove it if present.
                string refersTo = namedRange.RefersTo;
                if (refersTo.StartsWith("="))
                    refersTo = refersTo.Substring(1);

                // If the reference includes a sheet name (e.g., "Sheet1!A1:B2"), remove it.
                int exclIndex = refersTo.IndexOf('!');
                if (exclIndex >= 0)
                    refersTo = refersTo.Substring(exclIndex + 1);

                Aspose.Cells.Range editableRange = worksheet.Cells.CreateRange(refersTo);
                int startRow = editableRange.FirstRow;
                int startColumn = editableRange.FirstColumn;
                int rowCount = editableRange.RowCount;
                int columnCount = editableRange.ColumnCount;

                Console.WriteLine($"Editable range \"{rangeName}\" resolved to: {editableRange.RefersTo}");
                Console.WriteLine($"StartRow={startRow}, StartColumn={startColumn}, Rows={rowCount}, Columns={columnCount}");

                // 1. Lock every cell in the worksheet
                Cells cells = worksheet.Cells;
                int maxRow = cells.MaxDataRow;
                int maxColumn = cells.MaxDataColumn;

                // Ensure we cover the whole used area plus the editable range
                maxRow = Math.Max(maxRow, startRow + rowCount - 1);
                maxColumn = Math.Max(maxColumn, startColumn + columnCount - 1);

                for (int i = 0; i <= maxRow; i++)
                {
                    for (int j = 0; j <= maxColumn; j++)
                    {
                        Style style = cells[i, j].GetStyle();
                        style.IsLocked = true; // lock the cell
                        cells[i, j].SetStyle(style);
                    }
                }

                // 2. Unlock cells that belong to the named range
                for (int i = startRow; i < startRow + rowCount; i++)
                {
                    for (int j = startColumn; j < startColumn + columnCount; j++)
                    {
                        Style style = cells[i, j].GetStyle();
                        style.IsLocked = false; // make editable
                        cells[i, j].SetStyle(style);
                    }
                }

                // 3. Protect the worksheet so that locked cells cannot be edited
                worksheet.Protect(ProtectionType.All);

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Successfully saved the protected workbook to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}