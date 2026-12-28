using System;
using System.IO;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

class Program
{
    static void Main()
    {
        try
        {
            // Path to an optional input workbook. If it does not exist, a new workbook will be created.
            string inputPath = "input.xlsx";
            Workbook workbook;

            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            else
            {
                workbook = new Workbook();
                Console.WriteLine("Input file not found. Created a new workbook.");
            }

            // Work with the first worksheet.
            Worksheet worksheet = workbook.Worksheets[0];

            // Determine the last row that contains data in column A (zero‑based index).
            // MaxDataRow returns -1 when the sheet is completely empty.
            int lastDataRow = worksheet.Cells.MaxDataRow;

            // If column A is empty, populate it with sample data for demonstration.
            if (lastDataRow < 0)
            {
                Console.WriteLine("Column A is empty. Populating with sample data.");
                for (int i = 0; i < 10; i++)
                {
                    worksheet.Cells[i, 0].PutValue($"Item {i + 1}");
                }
                // Re‑evaluate after populating.
                lastDataRow = worksheet.Cells.MaxDataRow;
                Console.WriteLine($"Populated column A with {lastDataRow + 1} rows.");
            }
            else
            {
                Console.WriteLine($"Column A already contains data up to row {lastDataRow + 1}.");
            }

            // Build the address for the dynamic range: A1 to the last filled row in column A.
            int firstRow = 0;          // Row 1 (zero‑based)
            int firstColumn = 0;       // Column A (zero‑based)
            int rowCount = lastDataRow - firstRow + 1;
            int columnCount = 1;       // Only column A

            // Create the range object.
            AsposeRange dynamicRange = worksheet.Cells.CreateRange(firstRow, firstColumn, rowCount, columnCount);

            // Assign a name to the range. This name can be used in formulas or other APIs.
            dynamicRange.Name = "DynamicColumnARange";

            // Output information about the created named range.
            Console.WriteLine($"Created named range \"{dynamicRange.Name}\" with address {dynamicRange.RefersTo}.");

            // Save the workbook to a new file.
            string outputPath = "output.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            // Report any unexpected errors without hiding them.
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}