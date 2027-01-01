// Title: Copy a single worksheet row with formulas, comments, and formatting using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# copy row with formulas and comments | How to duplicate a row in the same worksheet preserving formatting using Aspose.Cells | Cells.CopyRow method example for copying rows in .NET | Copy Excel row to another position while keeping cell styles with Aspose.Cells | Preserve Excel formulas when copying rows programmatically in C#
// Tags: Aspose.Cells copy row preserving formulas | Cells.CopyRow retain cell formatting | duplicate worksheet row .NET | Excel row copy with comments | recalculate formulas after row copy Aspose

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsCopyRowDemo
{
    // The example loads an Excel workbook, validates source and destination row indices, and uses Cells.CopyRow to duplicate a single row within the same worksheet while preserving values, formulas, comments, and formatting. After copying, it recalculates all formulas and saves the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (adjust as needed)
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // Row indices are zero‑based. Change these values to copy a different row.
            int sourceRowIndex = 1;      // e.g., copy row 2 (A2:...).
            int destinationRowIndex = 4; // e.g., paste into row 5.

            try
            {
                // Verify that the input file exists to avoid FileNotFoundException.
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file not found: '{inputPath}'.");
                    return;
                }

                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Get the first worksheet.
                Worksheet worksheet = workbook.Worksheets[0];

                // Get the cells collection.
                Cells cells = worksheet.Cells;

                // Ensure the source row exists.
                if (sourceRowIndex < 0 || sourceRowIndex > cells.MaxDataRow)
                {
                    Console.WriteLine($"Source row index {sourceRowIndex} is out of range.");
                    return;
                }

                // Ensure the destination row index is valid.
                if (destinationRowIndex < 0)
                {
                    Console.WriteLine($"Destination row index {destinationRowIndex} is invalid.");
                    return;
                }

                // Copy the entire row (values, formulas, comments, formatting).
                // Use the overload that requires the source Cells object.
                cells.CopyRow(cells, sourceRowIndex, destinationRowIndex);
                Console.WriteLine($"Row {sourceRowIndex + 1} copied to row {destinationRowIndex + 1}.");

                // Recalculate all formulas so that any relative references are updated.
                workbook.CalculateFormula();

                // Save the modified workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
