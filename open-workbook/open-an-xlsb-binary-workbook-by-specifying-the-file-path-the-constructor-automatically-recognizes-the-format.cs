// Title: Load an XLSB binary workbook from a file path with Aspose.Cells for .NET
// Common Searches: c# aspose.cells open xlsb workbook from file path | how to load binary xlsb file using Aspose.Cells Workbook constructor | aspose.cells automatically detect file format when opening a workbook | read first worksheet name and cell A1 value from an xlsb using Aspose.Cells | validate file existence before opening an Excel workbook with Aspose.Cells in C#
// Tags: load xlsb workbook Aspose.Cells | auto-detect workbook format Aspose.Cells | retrieve first worksheet name C# | read cell A1 value Aspose.Cells | file existence check before workbook load

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsOpenXlsb
{
    // The example verifies that the specified XLSB file exists, then creates a Workbook instance using the file path. Aspose.Cells automatically detects the XLSB format, after which the code outputs the workbook's file format, worksheet count, the name of the first worksheet, and the value of cell A1 if present, while handling any loading or processing exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the XLSB file. Adjust the path as needed.
            string filePath = "sample.xlsb";

            // Verify that the file exists before attempting to open it.
            if (!File.Exists(filePath))
            {
                Console.WriteLine($"Error: The file \"{filePath}\" does not exist.");
                return;
            }

            try
            {
                // The Workbook constructor automatically detects the file format (XLSB in this case).
                using (Workbook workbook = new Workbook(filePath))
                {
                    Console.WriteLine("Workbook loaded successfully.");

                    // Display basic workbook information.
                    Console.WriteLine($"File Format: {workbook.FileFormat}");
                    Console.WriteLine($"Number of Worksheets: {workbook.Worksheets.Count}");

                    // Access the first worksheet.
                    Worksheet firstSheet = workbook.Worksheets[0];
                    Console.WriteLine($"First Worksheet Name: {firstSheet.Name}");

                    // Read the value of cell A1 (if any) and output it.
                    Cell cellA1 = firstSheet.Cells["A1"];
                    if (cellA1.Value != null)
                    {
                        Console.WriteLine($"Cell A1 Value: {cellA1.Value}");
                    }
                    else
                    {
                        Console.WriteLine("Cell A1 is empty.");
                    }

                    // Optionally, you can perform additional operations here,
                    // such as iterating over cells, calculating formulas, etc.
                }
            }
            catch (Exception ex)
            {
                // Catch any exceptions that occur during loading or processing.
                Console.WriteLine($"An error occurred while opening the workbook: {ex.Message}");
                Console.WriteLine($"Stack Trace: {ex.StackTrace}");
            }
        }
    }
}
