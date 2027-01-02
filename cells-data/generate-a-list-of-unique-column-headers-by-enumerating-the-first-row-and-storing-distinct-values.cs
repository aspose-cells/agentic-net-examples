using System;
using System.Collections.Generic;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Expect the path to the Excel file as the first argument.
        if (args.Length == 0)
        {
            Console.WriteLine("Usage: Program.exe <input_excel_file_path>");
            return;
        }

        string inputPath = args[0];

        try
        {
            // Load the workbook from the specified file.
            Workbook workbook = new Workbook(inputPath);

            // Access the first worksheet (index 0).
            Worksheet worksheet = workbook.Worksheets[0];

            // Get the cells collection of the worksheet.
            Cells cells = worksheet.Cells;

            // Determine the last column that contains data in the first row.
            int maxColumn = cells.MaxColumn; // zero‑based index

            // Use a HashSet to store distinct header values (case‑insensitive).
            HashSet<string> uniqueHeaders = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            // Enumerate each cell in the first row (row index 0).
            for (int col = 0; col <= maxColumn; col++)
            {
                Cell cell = cells[0, col];
                // Retrieve the string representation of the cell value.
                string header = cell?.StringValue?.Trim();

                // Skip empty or null values.
                if (!string.IsNullOrEmpty(header))
                {
                    uniqueHeaders.Add(header); // HashSet.Add returns false if already present.
                }
            }

            // Output the distinct headers.
            Console.WriteLine("Unique column headers found in the first row:");
            foreach (string header in uniqueHeaders)
            {
                Console.WriteLine(header);
            }
        }
        catch (Exception ex)
        {
            // Report any errors encountered while processing the file.
            Console.WriteLine($"Error processing file '{inputPath}': {ex.Message}");
        }
    }
}