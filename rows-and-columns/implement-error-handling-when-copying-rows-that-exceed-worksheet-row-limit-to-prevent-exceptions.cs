// Title: How to safely copy a row in Aspose.Cells for .NET without exceeding Excel's maximum row limit
// Common Searches: Aspose.Cells copy row with validation for Excel row limit in C# | C# prevent out of range exception when copying rows using Aspose.Cells | Check row index before using Cells.CopyRow in Aspose.Cells | Handle Excel max rows error while copying rows with Aspose.Cells .NET | Validate destination row index in Aspose.Cells row copy operation
// Tags: Aspose.Cells row copy bounds checking | Excel maximum rows validation Aspose.Cells | C# Cells.CopyRow safe usage | Aspose.Cells exception handling row copy | Workbook save error handling Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsRowCopyExample
{
    // The example loads a workbook, verifies that both source and destination row indices are within Excel's 1,048,576‑row limit using a helper method, and then copies the row with Cells.CopyRow inside a try‑catch block. It also checks for missing input files, creates the output directory if needed, and handles any errors that occur while saving the workbook, providing clear console messages for each failure scenario.
    class Program
    {
        // Excel's maximum number of rows (1‑based count). 0‑based index max is MaxRows - 1.
        private const int MaxRows = 1_048_576;

        static void Main(string[] args)
        {
            // Paths – adjust as needed or pass via command‑line arguments.
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // Validate input file existence.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);
                // Work with the first worksheet for this demo.
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Example parameters – copy row 2 (zero‑based) to row 1,000,000.
                int sourceRowIndex = 2;               // third row in the sheet.
                int destinationRowIndex = 1_000_000;  // a row close to the limit.

                Console.WriteLine($"Attempting to copy row {sourceRowIndex} to row {destinationRowIndex}...");

                // Perform safe copy with explicit bounds checking.
                if (IsRowIndexValid(sourceRowIndex) && IsRowIndexValid(destinationRowIndex))
                {
                    try
                    {
                        // Copy within the same worksheet. Use overload that takes source Cells.
                        cells.CopyRow(cells, sourceRowIndex, destinationRowIndex);
                        Console.WriteLine("Row copied successfully.");
                    }
                    catch (Exception copyEx)
                    {
                        Console.WriteLine("Error during row copy:");
                        Console.WriteLine(copyEx.Message);
                    }
                }
                else
                {
                    Console.WriteLine("Copy operation aborted: source or destination row index exceeds worksheet limits.");
                }

                // Ensure the output directory exists.
                try
                {
                    string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                    if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                    {
                        Directory.CreateDirectory(outputDir);
                    }

                    // Save the modified workbook.
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved to \"{outputPath}\".");
                }
                catch (Exception saveEx)
                {
                    Console.WriteLine("Error saving the workbook:");
                    Console.WriteLine(saveEx.Message);
                }
            }
            catch (Exception ex)
            {
                // Catch any unexpected exceptions (e.g., out‑of‑range, file I/O, etc.).
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <param name="rowIndex">Zero‑based row index to validate.</param>
        /// <returns>True if the index is valid; otherwise false.</returns>
        private static bool IsRowIndexValid(int rowIndex)
        {
            // Row index must be non‑negative and less than the maximum rows supported by Excel.
            return rowIndex >= 0 && rowIndex < MaxRows;
        }
    }
}
