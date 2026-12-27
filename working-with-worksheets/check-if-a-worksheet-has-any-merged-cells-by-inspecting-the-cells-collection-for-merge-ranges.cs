using System;
using System.IO;
using Aspose.Cells;

namespace CheckMergedCellsDemo
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Expects a single argument: the path to the Excel file to be inspected.
        /// </summary>
        /// <param name="args">Command‑line arguments.</param>
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length != 1)
            {
                Console.WriteLine("Usage: CheckMergedCellsDemo <excel-file-path>");
                return;
            }

            string filePath = args[0];

            if (!File.Exists(filePath))
            {
                Console.WriteLine($"Error: File not found – \"{filePath}\"");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(filePath);

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Console.WriteLine($"Worksheet: \"{sheet.Name}\"");

                    bool hasMerged = HasMergedCells(sheet);
                    Console.WriteLine(hasMerged
                        ? "  → The worksheet contains merged cells."
                        : "  → No merged cells found.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An exception occurred while processing the file: {ex.Message}");
            }
        }

        /// <summary>
        /// Determines whether the specified worksheet contains any merged cells.
        /// The check is performed by scanning the Cells collection and inspecting the IsMerged flag.
        /// </summary>
        /// <param name="worksheet">The worksheet to inspect.</param>
        /// <returns>True if at least one merged cell is present; otherwise false.</returns>
        private static bool HasMergedCells(Worksheet worksheet)
        {
            try
            {
                // Determine the bounds of the used area.
                int maxRow = worksheet.Cells.MaxDataRow;
                int maxCol = worksheet.Cells.MaxDataColumn;

                // If there is no data at all, there cannot be merged cells.
                if (maxRow < 0 || maxCol < 0)
                    return false;

                // Scan each cell within the used range.
                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell cell = worksheet.Cells[row, col];
                        if (cell.IsMerged)
                            return true;
                    }
                }

                // No merged cells detected.
                return false;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error checking merged cells: {ex.Message}");
                return false;
            }
        }
    }
}