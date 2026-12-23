using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        const string filePath = "input.xlsx";

        // Verify that the input file exists to avoid FileNotFoundException
        if (!File.Exists(filePath))
        {
            Console.WriteLine($"Error: The file \"{filePath}\" was not found.");
            return;
        }

        try
        {
            // Open a file stream for the Excel file
            using (FileStream stream = new FileStream(filePath, FileMode.Open, FileAccess.Read))
            {
                // Load the workbook directly from the stream using the appropriate constructor
                Workbook workbook = new Workbook(stream);

                // At this point the workbook is loaded and can be used further
                Console.WriteLine("Workbook loaded successfully.");
            } // The using block automatically closes the stream
        }
        catch (Exception ex)
        {
            // Handle any runtime exceptions gracefully
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}