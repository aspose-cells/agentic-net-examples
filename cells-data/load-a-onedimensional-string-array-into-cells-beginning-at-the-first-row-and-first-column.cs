using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Define the one‑dimensional string array to be loaded into the worksheet.
        string[] values = new string[]
        {
            "First",
            "Second",
            "Third",
            "Fourth",
            "Fifth"
        };

        try
        {
            // Create a new workbook. The default format is XLSX.
            Workbook workbook = new Workbook();

            // Access the first (default) worksheet.
            Worksheet worksheet = workbook.Worksheets[0];

            // Obtain the Cells collection of the worksheet.
            Cells cells = worksheet.Cells;

            // Load the array into cells starting at row 0 (first row) and column 0 (first column).
            // Each element occupies a new row in column A.
            for (int rowIndex = 0; rowIndex < values.Length; rowIndex++)
            {
                // Cells[row, column] uses zero‑based indexes.
                cells[rowIndex, 0].PutValue(values[rowIndex]);
            }

            // Save the workbook to disk.
            string outputFile = "StringArrayToCells.xlsx";
            workbook.Save(outputFile, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook successfully saved to \"{outputFile}\".");
        }
        catch (Exception ex)
        {
            // Report any errors that occur during processing.
            Console.Error.WriteLine($"Error: {ex.Message}");
        }
    }
}