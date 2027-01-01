using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsLoadExample
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the input file path.
            // If a path is supplied as the first command‑line argument, use it; otherwise fall back to a default name.
            string inputPath = args.Length > 0 ? args[0] : "sample.xlsx";

            // Verify that the file exists before attempting to load it.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook using the constructor that accepts a file name.
                // This automatically detects the format (XLS, XLSX, etc.).
                Workbook workbook = new Workbook(inputPath);

                // Output basic information about the loaded workbook.
                Console.WriteLine($"Workbook loaded successfully from \"{inputPath}\".");
                Console.WriteLine($"Number of worksheets: {workbook.Worksheets.Count}");

                // List worksheet names.
                for (int i = 0; i < workbook.Worksheets.Count; i++)
                {
                    Worksheet sheet = workbook.Worksheets[i];
                    Console.WriteLine($"  Sheet {i + 1}: \"{sheet.Name}\"");
                }

                // Demonstrate reading a cell value from the first worksheet (A1) if it exists.
                Worksheet firstSheet = workbook.Worksheets[0];
                Cell cellA1 = firstSheet.Cells["A1"];
                if (cellA1 != null && cellA1.Value != null)
                {
                    Console.WriteLine($"Value of cell A1 in sheet \"{firstSheet.Name}\": {cellA1.Value}");
                }
                else
                {
                    Console.WriteLine($"Cell A1 in sheet \"{firstSheet.Name}\" is empty.");
                }

                // Save a copy of the workbook to a new file to prove that saving works.
                string outputPath = Path.Combine(Path.GetDirectoryName(inputPath) ?? "", "output_copy.xlsx");
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved as copy to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Catch any exception thrown by Aspose.Cells or the .NET runtime and display it.
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
                Console.WriteLine($"Stack Trace: {ex.StackTrace}");
            }
        }
    }
}