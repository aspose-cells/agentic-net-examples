using Aspose.Cells;
using System;
using System.Globalization;
using System.IO;

class Program
{
    static void Main()
    {
        try
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            // Verify input file exists to avoid FileNotFoundException
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: {inputPath}");
                return;
            }

            // Load the workbook
            Workbook workbook;
            try
            {
                workbook = new Workbook(inputPath);
            }
            catch (Exception loadEx)
            {
                Console.WriteLine($"Failed to load workbook: {loadEx.Message}");
                return;
            }

            // Access the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Determine the range of rows that contain data
            int firstRow = worksheet.Cells.MinRow;
            int lastRow = worksheet.Cells.MaxRow;

            // Loop through each row
            for (int row = firstRow; row <= lastRow; row++)
            {
                // Assume the original date is in column A (index 0)
                Cell dateCell = worksheet.Cells[row, 0];

                // Process only if the cell actually contains a date/time value
                if (dateCell.Type == CellValueType.IsDateTime)
                {
                    // Retrieve the DateTime value directly
                    DateTime dateValue = dateCell.DateTimeValue;

                    // Convert to ISO 8601 format (e.g., 2023-08-15T13:45:30.0000000Z)
                    string iso8601String = dateValue.ToString("o", CultureInfo.InvariantCulture);

                    // Write the ISO string to column B (index 1) of the same row
                    worksheet.Cells[row, 1].PutValue(iso8601String);
                }
            }

            // Save the modified workbook
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to {outputPath}");
            }
            catch (Exception saveEx)
            {
                Console.WriteLine($"Failed to save workbook: {saveEx.Message}");
            }
        }
        catch (Exception ex)
        {
            // Log unexpected errors
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}