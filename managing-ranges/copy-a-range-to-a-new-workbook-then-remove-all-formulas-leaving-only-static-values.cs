// Title: Copy a specific cell range to a new workbook as static values using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# copy range to new workbook without formulas | How to export selected Excel cells as values only with Aspose.Cells | C# Aspose.Cells copy A1:C10 to new file preserving only values | Remove formulas after copying range in Aspose.Cells .NET | Save copied range as static values in a separate workbook using Aspose.Cells
// Tags: Aspose.Cells copy range values only | Aspose.Cells create new workbook from range | Aspose.Cells Range.CopyValue method | C# export Excel range as static values | Aspose.Cells remove formulas during copy

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsCopyRange
{
    // The example loads a source Excel file, defines a cell range, copies only the cell values (excluding formulas and formatting) into an equally sized range in a newly created workbook, and saves the result as a static‑value XLSX file.
    class Program
    {
        /// <param name="args">
        /// args[0] - Path to the source Excel file (required).
        /// args[1] - Range address to copy, e.g. "A1:C10" (optional, defaults to "A1:C10").
        /// </param>
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: AsposeCellsCopyRange <sourceFilePath> [rangeAddress]");
                return;
            }

            string sourcePath = args[0];
            string rangeAddress = args.Length > 1 ? args[1] : "A1:C10";

            // Verify source file exists
            if (!File.Exists(sourcePath))
            {
                Console.WriteLine($"Error: Source file \"{sourcePath}\" does not exist.");
                return;
            }

            try
            {
                // Load the source workbook
                Workbook sourceWorkbook = new Workbook(sourcePath);
                Worksheet sourceSheet = sourceWorkbook.Worksheets[0]; // first worksheet
                Cells sourceCells = sourceSheet.Cells;

                // Create the source range
                Aspose.Cells.Range sourceRange = sourceCells.CreateRange(rangeAddress);

                // Ensure the source range contains cells
                if (sourceRange.RowCount == 0 || sourceRange.ColumnCount == 0)
                {
                    Console.WriteLine($"Error: The specified range \"{rangeAddress}\" is empty or invalid.");
                    return;
                }

                // Create a new workbook for the destination
                Workbook destWorkbook = new Workbook(); // contains one default worksheet
                Worksheet destSheet = destWorkbook.Worksheets[0];
                Cells destCells = destSheet.Cells;

                // Create a destination range of the same size starting at A1
                Aspose.Cells.Range destRange = destCells.CreateRange(0, 0, sourceRange.RowCount, sourceRange.ColumnCount);

                // Copy only the values (no formulas, formatting, etc.)
                destRange.CopyValue(sourceRange);

                // Save the destination workbook
                string outputPath = "output.xlsx";
                destWorkbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Range \"{rangeAddress}\" copied successfully to \"{outputPath}\" with values only.");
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
