using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Ensure a file path is provided
        if (args.Length == 0)
        {
            Console.WriteLine("Usage: Program <excel-file-path>");
            return;
        }

        string filePath = args[0];

        // Verify the file exists before attempting to load
        if (!File.Exists(filePath))
        {
            Console.WriteLine($"Error: The file \"{filePath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook from the specified path
            using (Workbook workbook = new Workbook(filePath))
            {
                // Basic verification that the workbook is usable
                Console.WriteLine($"Workbook loaded successfully from \"{filePath}\".");
                Console.WriteLine($"Number of worksheets: {workbook.Worksheets.Count}");

                // List worksheet names for additional confirmation
                for (int i = 0; i < workbook.Worksheets.Count; i++)
                {
                    Console.WriteLine($"  Sheet {i + 1}: {workbook.Worksheets[i].Name}");
                }
            }
        }
        catch (Exception ex)
        {
            // Report any errors encountered during loading
            Console.WriteLine($"Failed to load workbook: {ex.Message}");
        }
    }
}