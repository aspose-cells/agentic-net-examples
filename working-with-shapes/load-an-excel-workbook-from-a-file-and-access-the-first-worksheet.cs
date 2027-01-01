using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Determine the Excel file to load.
        // If a path is supplied as a command‑line argument it is used,
        // otherwise a default file name "sample.xlsx" in the current directory is assumed.
        string filePath = args.Length > 0 ? args[0] : "sample.xlsx";

        // Verify that the file exists before attempting to open it.
        if (!File.Exists(filePath))
        {
            Console.WriteLine($"Error: The file \"{filePath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook from the specified file.
            // The Workbook(string) constructor opens the file and parses its contents.
            using (Workbook workbook = new Workbook(filePath))
            {
                // Access the first worksheet (index 0) in the workbook.
                Worksheet firstWorksheet = workbook.Worksheets[0];

                Console.WriteLine($"Workbook loaded successfully from \"{filePath}\".");
                Console.WriteLine($"First worksheet name: {firstWorksheet.Name}");

                // Optional: demonstrate reading a cell value from the first worksheet.
                // This shows that the worksheet is fully usable after loading.
                if (firstWorksheet.Cells.MaxDataRow >= 0 && firstWorksheet.Cells.MaxDataColumn >= 0)
                {
                    var cell = firstWorksheet.Cells[0, 0]; // Cell A1
                    Console.WriteLine($"Cell A1 value: {(cell.Value ?? "null")}");
                }
                else
                {
                    Console.WriteLine("The first worksheet contains no data.");
                }
            }
        }
        catch (Exception ex)
        {
            // Any exception (e.g., file format not supported, corrupted file) is reported.
            Console.WriteLine($"Exception while loading workbook: {ex.Message}");
        }
    }
}