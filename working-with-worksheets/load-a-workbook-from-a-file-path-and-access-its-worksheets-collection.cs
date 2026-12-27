using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Determine the Excel file path
        string filePath;
        if (args.Length > 0)
        {
            filePath = args[0];
        }
        else
        {
            Console.WriteLine("Usage: Program <excel-file-path>");
            return;
        }

        // Verify that the file exists
        if (!File.Exists(filePath))
        {
            Console.WriteLine($"Error: File not found at \"{filePath}\"");
            return;
        }

        try
        {
            // Load the workbook from the specified file path
            Workbook workbook = new Workbook(filePath);

            // Access the worksheets collection
            WorksheetCollection worksheets = workbook.Worksheets;

            Console.WriteLine($"Workbook loaded successfully from \"{filePath}\".");
            Console.WriteLine($"Total worksheets: {worksheets.Count}");

            // Iterate through each worksheet and display its name
            for (int i = 0; i < worksheets.Count; i++)
            {
                Worksheet sheet = worksheets[i];
                Console.WriteLine($"Worksheet {i + 1}: \"{sheet.Name}\"");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred while loading the workbook: {ex.Message}");
        }
    }
}