using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Path to the Excel file to be loaded
        string filePath = @"C:\Path\To\Your\File.xlsx";

        Workbook workbook = null;

        try
        {
            // Load the workbook from the specified file path
            workbook = new Workbook(filePath);
            // If no exception is thrown, the workbook opened successfully
            Console.WriteLine("Workbook loaded successfully.");
        }
        catch (Exception ex)
        {
            // Handle any errors that occur during loading
            Console.WriteLine($"Failed to load workbook: {ex.Message}");
        }

        // Additional verification (optional)
        if (workbook != null)
        {
            Console.WriteLine($"Number of worksheets: {workbook.Worksheets.Count}");
        }
    }
}