using System;
using Aspose.Cells;

namespace WorksheetSync
{
    class Program
    {
        static void Main(string[] args)
        {
            // Expected arguments: <source.xlsx> <target.xlsx> <output.xlsx>
            if (args.Length != 3)
            {
                Console.WriteLine("Usage: WorksheetSync <source.xlsx> <target.xlsx> <output.xlsx>");
                return;
            }

            string sourcePath = args[0];
            string targetPath = args[1];
            string outputPath = args[2];

            if (!System.IO.File.Exists(sourcePath))
            {
                Console.WriteLine($"Source file not found: {sourcePath}");
                return;
            }

            if (!System.IO.File.Exists(targetPath))
            {
                Console.WriteLine($"Target file not found: {targetPath}");
                return;
            }

            try
            {
                // Load workbooks
                Workbook sourceWorkbook = new Workbook(sourcePath);
                Workbook targetWorkbook = new Workbook(targetPath);

                // For simplicity we work with the first worksheet of each workbook.
                // Adjust indices or names as needed.
                Worksheet sourceSheet = sourceWorkbook.Worksheets[0];
                Worksheet targetSheet = targetWorkbook.Worksheets[0];

                // Determine the used range of the source sheet.
                int maxRow = sourceSheet.Cells.MaxDataRow;
                int maxCol = sourceSheet.Cells.MaxDataColumn;

                int changesCopied = 0;

                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell srcCell = sourceSheet.Cells[row, col];
                        Cell tgtCell = targetSheet.Cells[row, col];

                        if (!CellValuesEqual(srcCell, tgtCell) || !FormulasEqual(srcCell, tgtCell))
                        {
                            // Copy formula if present; otherwise copy the evaluated value.
                            if (!string.IsNullOrEmpty(srcCell.Formula))
                            {
                                tgtCell.Formula = srcCell.Formula;
                            }
                            else
                            {
                                tgtCell.PutValue(srcCell.Value);
                            }

                            // Copy style (font, color, number format, etc.)
                            tgtCell.SetStyle(srcCell.GetStyle());

                            changesCopied++;
                        }
                    }
                }

                // Save the synchronized workbook.
                targetWorkbook.Save(outputPath);
                Console.WriteLine($"Synchronization complete. {changesCopied} cell(s) updated.");
                Console.WriteLine($"Output saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during synchronization:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <summary>
        /// Determines whether two cells have equivalent values.
        /// Handles nulls, numbers (with tolerance), DateTime, and other types.
        /// </summary>
        private static bool CellValuesEqual(Cell a, Cell b)
        {
            object valA = a?.Value;
            object valB = b?.Value;

            if (valA == null && valB == null)
                return true;
            if (valA == null || valB == null)
                return false;

            // Numeric comparison with tolerance
            if (valA is double dA && valB is double dB)
            {
                const double tolerance = 1e-9;
                return Math.Abs(dA - dB) < tolerance;
            }

            // DateTime comparison
            if (valA is DateTime dtA && valB is DateTime dtB)
            {
                return dtA.Ticks == dtB.Ticks;
            }

            // For other IComparable types, use Equals
            return valA.Equals(valB);
        }

        /// <summary>
        /// Determines whether two cells have the same formula string.
        /// </summary>
        private static bool FormulasEqual(Cell a, Cell b)
        {
            string fA = a?.Formula;
            string fB = b?.Formula;

            // Treat null/empty as equal
            if (string.IsNullOrEmpty(fA) && string.IsNullOrEmpty(fB))
                return true;

            return string.Equals(fA, fB, StringComparison.Ordinal);
        }
    }
}