using System;
using System.IO;
using Aspose.Cells;

namespace FindOptionsVisibleCellsDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            const string inputFile = "DataCleanupInput.xlsx";
            const string outputFile = "DataCleanupOutput.xlsx";

            // Verify that the input file exists
            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Error: Input file \"{inputFile}\" not found.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputFile);
                Worksheet worksheet = workbook.Worksheets[0];

                // Retrieve the named range defined at the workbook level
                // Named ranges are accessed via the workbook's Worksheets collection
                Name namedRange = workbook.Worksheets.Names["MyRange"];
                if (namedRange == null)
                {
                    Console.WriteLine("Error: Named range \"MyRange\" was not found in the workbook.");
                    return;
                }

                // Resolve the range address (e.g., "Sheet1!$A$1:$B$2")
                string refersTo = namedRange.RefersTo;
                if (string.IsNullOrEmpty(refersTo))
                {
                    Console.WriteLine("Error: Named range \"MyRange\" does not contain a valid reference.");
                    return;
                }

                // Remove sheet name if present because we already have the worksheet
                string rangeAddress = refersTo;
                int exclPos = refersTo.IndexOf('!');
                if (exclPos >= 0 && exclPos < refersTo.Length - 1)
                {
                    rangeAddress = refersTo.Substring(exclPos + 1);
                }

                // Create a Range object from the address
                Aspose.Cells.Range range = worksheet.Cells.CreateRange(rangeAddress);
                if (range == null)
                {
                    Console.WriteLine("Error: Unable to create range from the named range reference.");
                    return;
                }

                const string textToFind = "TODO";
                int replaceCount = 0;

                // Iterate through cells in the range and clear matching visible cells
                foreach (Cell cell in range)
                {
                    if (cell.StringValue == textToFind && IsCellVisible(worksheet, cell))
                    {
                        cell.PutValue(string.Empty);
                        replaceCount++;
                    }
                }

                Console.WriteLine($"Data cleanup completed. Replaced {replaceCount} occurrence(s) of \"{textToFind}\" in visible cells of the named range \"MyRange\".");

                // Save the cleaned workbook
                workbook.Save(outputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        // Determines whether a cell is visible (its row and column are not hidden)
        private static bool IsCellVisible(Worksheet sheet, Cell cell)
        {
            // Row and column visibility are accessed via the Cells collection
            return !sheet.Cells.Rows[cell.Row].IsHidden && !sheet.Cells.Columns[cell.Column].IsHidden;
        }
    }
}