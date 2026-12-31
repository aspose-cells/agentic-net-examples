using System;
using System.IO;
using Aspose.Cells;

namespace RowCopyExample
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input and output Excel files.
            // Adjust these paths as needed for your environment.
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // Verify that the input file exists to avoid FileNotFoundException.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: {inputPath}");
                return;
            }

            try
            {
                // Load the workbook from the input file.
                Workbook workbook = new Workbook(inputPath);

                // Get the first worksheet (index 0). Change the index if you need a different sheet.
                Worksheet worksheet = workbook.Worksheets[0];

                // Aspose.Cells uses zero‑based indexing for rows.
                // Rows 5‑10 correspond to indices 4‑9 (6 rows total).
                // Destination rows 20‑25 correspond to index 19 (the first row of the destination range).
                int sourceStartRow = 4;        // Row 5
                int destinationStartRow = 19; // Row 20
                int rowCount = 6;             // Number of rows to copy (5‑10 inclusive)

                // Copy rows together with their data and formatting.
                // The overload requires the source Cells collection as the first argument.
                worksheet.Cells.CopyRows(worksheet.Cells, sourceStartRow, destinationStartRow, rowCount);

                // Save the modified workbook to the output file.
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Rows {sourceStartRow + 1}-{sourceStartRow + rowCount} have been copied to rows {destinationStartRow + 1}-{destinationStartRow + rowCount}.");
                Console.WriteLine($"Result saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}