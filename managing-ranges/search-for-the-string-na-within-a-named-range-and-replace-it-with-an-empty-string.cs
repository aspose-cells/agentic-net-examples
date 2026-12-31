using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsReplaceNA
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output workbooks.
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // Name of the named range to process.
            string namedRangeName = "MyRange";

            // Verify that the input file exists to avoid FileNotFoundException.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file \"{inputPath}\" was not found.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Retrieve the named range.
                Name namedRange = workbook.Worksheets.Names[namedRangeName];
                if (namedRange == null)
                {
                    Console.WriteLine($"Named range \"{namedRangeName}\" was not found.");
                    return;
                }

                // Get the actual cell range that the name refers to.
                // Use fully qualified Aspose.Cells.Range to avoid ambiguity with System.Range.
                Aspose.Cells.Range range = namedRange.GetRange();

                // Iterate through each cell in the range.
                for (int row = 0; row < range.RowCount; row++)
                {
                    for (int col = 0; col < range.ColumnCount; col++)
                    {
                        Cell cell = range[row, col];

                        // Case 1: Cell contains any Excel error value (e.g., #N/A, #DIV/0!, etc.).
                        if (cell.Type == CellValueType.IsError)
                        {
                            cell.PutValue(string.Empty);
                            continue;
                        }

                        // Case 2: Cell contains the literal string "#N/A".
                        if (cell.Type == CellValueType.IsString && cell.StringValue == "#N/A")
                        {
                            cell.PutValue(string.Empty);
                        }
                    }
                }

                // Save the modified workbook.
                workbook.Save(outputPath);
                Console.WriteLine($"Processing complete. Modified file saved as \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}