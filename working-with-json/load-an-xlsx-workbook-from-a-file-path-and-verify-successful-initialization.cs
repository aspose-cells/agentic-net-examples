using System;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Expect a file path as the first argument
        if (args.Length == 0)
        {
            Console.WriteLine("Usage: Program <path to .xlsx file>");
            return;
        }

        string filePath = args[0];

        try
        {
            // Load the workbook from the specified file path
            Workbook workbook = new Workbook(filePath);

            // Verify that the workbook was initialized correctly
            if (workbook.Worksheets == null)
            {
                Console.WriteLine("Failed: The workbook's Worksheets collection is null.");
                return;
            }

            Console.WriteLine($"Workbook loaded successfully.");
            Console.WriteLine($"Number of worksheets: {workbook.Worksheets.Count}");

            // Optionally display details of the first worksheet
            if (workbook.Worksheets.Count > 0)
            {
                Console.WriteLine($"First worksheet name: {workbook.Worksheets[0].Name}");
            }
        }
        catch (Exception ex)
        {
            // Report any errors that occurred during loading
            Console.WriteLine($"Error loading workbook: {ex.Message}");
        }
    }
}