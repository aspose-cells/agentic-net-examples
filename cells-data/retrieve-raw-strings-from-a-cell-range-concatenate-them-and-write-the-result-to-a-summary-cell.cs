using System;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace AsposeCellsExample
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input and output Excel files.
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            // Ensure the input file exists; otherwise, inform the user and exit.
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Input file \"{inputPath}\" not found. Please place the file in the executable directory.");
                return;
            }

            try
            {
                // Load the workbook from the input file.
                Workbook workbook = new Workbook(inputPath);

                // Access the first worksheet (index 0).
                Worksheet worksheet = workbook.Worksheets[0];

                // Define the range that contains the raw strings to be concatenated.
                // Example: cells A2 through A5 (zero‑based row/column indices).
                int startRow = 1;      // Row 2 in Excel (zero‑based)
                int startColumn = 0;   // Column A
                int totalRows = 4;     // Number of rows to include (A2:A5)
                int totalColumns = 1;  // Single column

                // Create the range object. Use fully qualified name to avoid ambiguity with System.Range.
                Aspose.Cells.Range range = worksheet.Cells.CreateRange(startRow, startColumn, totalRows, totalColumns);

                // Use StringBuilder for efficient concatenation.
                StringBuilder concatenated = new StringBuilder();

                // Iterate through each cell in the range.
                foreach (Cell cell in range)
                {
                    // Retrieve the raw string value of the cell.
                    // StringValue returns the cell's value as a string without any formatting.
                    string rawText = cell.StringValue ?? string.Empty;
                    concatenated.Append(rawText);
                }

                // Write the concatenated result to a summary cell, e.g., B1.
                worksheet.Cells["B1"].PutValue(concatenated.ToString());

                // Save the modified workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine("Concatenation completed successfully.");
                Console.WriteLine($"Result written to cell B1 of \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing.
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}