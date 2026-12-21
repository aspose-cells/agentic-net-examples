// Title: C# example: Load an Excel workbook from a file path and retrieve the first worksheet using Aspose.Cells
// Common Searches: C# Aspose.Cells load workbook from specific file path and get first sheet | How to open an Excel file with Aspose.Cells and read the first worksheet name in .NET | Aspose.Cells C# example for loading workbook and accessing worksheet index 0 | Validate Excel file existence before loading with Aspose.Cells in C# | Retrieve max data row and column counts from the first worksheet using Aspose.Cells
// Tags: initialize Aspose.Cells Workbook with file path | retrieve first worksheet by index Aspose.Cells | extract worksheet name using Aspose.Cells | determine max data rows and columns Aspose.Cells | check Excel file existence C# before loading

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsLoadExample
{
    // The program determines an Excel file path from command‑line arguments or a default location, verifies the file exists, creates an Aspose.Cells Workbook from that path, accesses the first worksheet (index 0), and prints the worksheet name along with the number of rows and columns that contain data, handling any exceptions that may occur.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the Excel file path.
            string filePath;
            if (args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
            {
                filePath = args[0];
            }
            else
            {
                // Default path relative to the executable directory.
                filePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "sample.xlsx");
            }

            // Validate the file existence.
            if (!File.Exists(filePath))
            {
                Console.Error.WriteLine($"Error: The file \"{filePath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook from the specified file.
                Workbook workbook = new Workbook(filePath);

                // Access the first worksheet (index 0).
                Worksheet firstWorksheet = workbook.Worksheets[0];

                // Output some basic information about the worksheet.
                Console.WriteLine($"Workbook loaded successfully from \"{filePath}\".");
                Console.WriteLine($"First worksheet name: {firstWorksheet.Name}");
                Console.WriteLine($"Number of rows with data: {firstWorksheet.Cells.MaxDataRow + 1}");
                Console.WriteLine($"Number of columns with data: {firstWorksheet.Cells.MaxDataColumn + 1}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An exception occurred while loading the workbook: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
