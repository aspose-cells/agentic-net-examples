using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Determine the Excel file path: use first command‑line argument or fallback to a default name.
        string filePath = args.Length > 0 ? args[0] : "sample.xlsx";

        // Verify that the file exists before attempting to load it.
        if (!File.Exists(filePath))
        {
            Console.Error.WriteLine($"Error: The file \"{filePath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook from the specified file.
            Workbook workbook = new Workbook(filePath);

            // Output basic information to confirm successful loading.
            Console.WriteLine($"Workbook loaded successfully from \"{filePath}\".");
            Console.WriteLine($"Number of worksheets: {workbook.Worksheets.Count}");
            Console.WriteLine($"File format: {workbook.FileFormat}");

            // If there is at least one worksheet, display its name.
            if (workbook.Worksheets.Count > 0)
            {
                Console.WriteLine($"First worksheet name: {workbook.Worksheets[0].Name}");
            }
        }
        catch (Exception ex)
        {
            // Report any exception that occurs during loading.
            Console.Error.WriteLine($"Failed to load workbook: {ex.GetType().Name} - {ex.Message}");
        }
    }
}