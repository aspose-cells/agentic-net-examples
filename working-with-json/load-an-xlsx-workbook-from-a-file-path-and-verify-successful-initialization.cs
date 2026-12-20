// Title: C# example: Load an XLSX workbook from a file path and confirm successful initialization with Aspose.Cells
// Common Searches: c# aspose.cells load workbook from file path and check worksheet count | aspose.cells verify workbook loaded successfully in .net | read cell A1 after opening an Excel file with Aspose.Cells C# | handle missing Excel file error when using Aspose.Cells Workbook constructor | use Workbook(string) constructor to open XLSX and validate content in C#
// Tags: Workbook(string) constructor Aspose.Cells | load XLSX workbook from file path C# | validate worksheet count Aspose.Cells | read cell A1 Aspose.Cells C# | missing Excel file handling Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsLoadDemo
{
    // The sample determines the Excel file path (from command‑line arguments or a default), checks that the file exists, loads it into an Aspose.Cells Workbook using the string‑path constructor, verifies the workbook is not null and contains at least one worksheet, then reads the first worksheet's name and the value of cell A1, outputting these details while handling any exceptions.
    class Program
    {
        /// <param name="args">
        /// Optional command‑line arguments. If provided, the first argument is treated as the path to the XLSX file to load.
        /// </param>
        static void Main(string[] args)
        {
            // Determine the workbook file path.
            string workbookPath;
            if (args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
            {
                workbookPath = args[0];
            }
            else
            {
                // Default path – adjust this to point to a real file on your machine.
                workbookPath = "sample.xlsx";
            }

            Console.WriteLine($"Attempting to load workbook from: {workbookPath}");

            // Verify that the file exists before attempting to load.
            if (!File.Exists(workbookPath))
            {
                Console.Error.WriteLine($"Error: File not found at '{workbookPath}'.");
                Environment.Exit(1);
            }

            try
            {
                // Load the workbook using the constructor that accepts a file path.
                // This uses the exact signature: public Workbook(string file)
                Workbook workbook = new Workbook(workbookPath);

                // Basic verification that the workbook was initialized correctly.
                // 1. Ensure the workbook object is not null (constructor would have thrown otherwise).
                // 2. Verify that at least one worksheet is present.
                // 3. Optionally, read a known cell to confirm data accessibility.
                if (workbook == null)
                {
                    Console.Error.WriteLine("Error: Workbook instance is null after loading.");
                    Environment.Exit(1);
                }

                int sheetCount = workbook.Worksheets.Count;
                if (sheetCount == 0)
                {
                    Console.Error.WriteLine("Error: Workbook contains no worksheets.");
                    Environment.Exit(1);
                }

                // Access the first worksheet and read cell A1 (if it exists) to demonstrate successful data access.
                Worksheet firstSheet = workbook.Worksheets[0];
                Cell cellA1 = firstSheet.Cells["A1"];
                string cellValue = cellA1?.Value?.ToString() ?? "(empty)";

                Console.WriteLine("Workbook loaded successfully.");
                Console.WriteLine($"Number of worksheets: {sheetCount}");
                Console.WriteLine($"First worksheet name: {firstSheet.Name}");
                Console.WriteLine($"Value of cell A1 in the first worksheet: {cellValue}");
            }
            catch (Exception ex)
            {
                // Catch any exception thrown by Aspose.Cells or the .NET runtime and report it.
                Console.Error.WriteLine($"Exception occurred while loading the workbook: {ex.Message}");
                Console.Error.WriteLine($"Stack Trace: {ex.StackTrace}");
                Environment.Exit(1);
            }
        }
    }
}
