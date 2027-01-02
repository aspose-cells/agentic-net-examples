using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsCellReader
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the input Excel file. Adjust as needed.
            string inputFilePath = "sample.xlsx";

            // Verify that the file exists before attempting to load it.
            if (!File.Exists(inputFilePath))
            {
                Console.Error.WriteLine($"Error: Input file \"{inputFilePath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook from the specified file.
                Workbook workbook = new Workbook(inputFilePath);

                // Get the first worksheet (index 0). You can change the index or name as required.
                Worksheet worksheet = workbook.Worksheets[0];

                // Define zero‑based row and column indices.
                int rowIndex = 1;      // Second row (zero‑based)
                int columnIndex = 2;   // Third column (zero‑based)

                // Access the cell using the zero‑based indices.
                Cell cell = worksheet.Cells[rowIndex, columnIndex];

                // Retrieve the cell's value. The Value property returns an object that may be null.
                object cellValue = cell.Value;

                // Log the result to the console.
                Console.WriteLine($"Cell [{rowIndex}, {columnIndex}] Value: {(cellValue ?? "null")}");
            }
            catch (Exception ex)
            {
                // Log any unexpected exceptions.
                Console.Error.WriteLine("An error occurred while reading the cell:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}