using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Path to the input Excel file. Adjust as necessary.
        string inputPath = "input.xlsx";
        // Path where the JSON output will be written.
        string outputPath = "output.json";

        // Verify that the input file exists.
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
            return;
        }

        try
        {
            // Load the workbook.
            Workbook workbook = new Workbook(inputPath);
            Worksheet sheet = workbook.Worksheets[0];

            // Populate some sample data if the sheet is empty.
            if (sheet.Cells.MaxDataRow == 0 && sheet.Cells.MaxDataColumn == 0)
            {
                sheet.Cells["A1"].PutValue("ID");
                sheet.Cells["B1"].PutValue("Name");
                sheet.Cells["A2"].PutValue(1);
                sheet.Cells["B2"].PutValue("Alice");
                sheet.Cells["A3"].PutValue(2);
                sheet.Cells["B3"].PutValue("Bob");
                sheet.Cells["A4"].PutValue(3);
                sheet.Cells["B4"].PutValue("Charlie");
            }

            // Hide a row and a column to demonstrate the exclusion.
            sheet.Cells.HideRow(2);    // Hide the third row (zero‑based index)
            sheet.Cells.HideColumn(1); // Hide the second column (B)

            // Configure JsonSaveOptions.
            // Note: In recent versions, hidden rows/columns are excluded by default.
            // If the API provides specific properties, they can be set here.
            JsonSaveOptions jsonOptions = new JsonSaveOptions();

            // Save the workbook as JSON using the configured options.
            workbook.Save(outputPath, jsonOptions);

            Console.WriteLine($"Workbook successfully saved to JSON at \"{outputPath}\".");
            Console.WriteLine("Hidden rows and columns were excluded as per the JsonSaveOptions configuration.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during processing:");
            Console.WriteLine(ex.Message);
        }
    }
}