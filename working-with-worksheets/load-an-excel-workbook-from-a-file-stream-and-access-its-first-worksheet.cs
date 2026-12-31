using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Path to the Excel file to be loaded.
        const string filePath = "input.xlsx";

        // Verify that the file exists before attempting to open it.
        if (!File.Exists(filePath))
        {
            Console.WriteLine($"Error: The file \"{filePath}\" was not found.");
            return;
        }

        try
        {
            // Open a read‑only file stream.
            using (FileStream stream = new FileStream(filePath, FileMode.Open, FileAccess.Read))
            {
                // Load the workbook from the stream.
                using (Workbook workbook = new Workbook(stream))
                {
                    // Access the first worksheet (index 0).
                    Worksheet firstWorksheet = workbook.Worksheets[0];

                    // Output basic information to confirm successful access.
                    Console.WriteLine($"First worksheet name: {firstWorksheet.Name}");

                    // Demonstrate reading a cell value (A1) if it exists.
                    Cell cellA1 = firstWorksheet.Cells["A1"];
                    if (cellA1.Value != null)
                    {
                        Console.WriteLine($"Cell A1 value: {cellA1.Value}");
                    }
                    else
                    {
                        Console.WriteLine("Cell A1 is empty.");
                    }
                }
            }
        }
        catch (Exception ex)
        {
            // Report any errors that occur during loading or processing.
            Console.WriteLine($"Exception: {ex.Message}");
        }
    }
}