// Title: Load, modify, and save an Excel workbook with Aspose.Cells in C# using a using block for deterministic disposal
// Common Searches: c# aspocells load workbook inside using block and save to new file | how to guarantee disposal of Aspose.Cells Workbook objects in .NET | example of saving Aspose.Cells workbook to a FileStream with using statement | deterministic cleanup of Excel resources when using Aspose.Cells | using statement pattern for Aspose.Cells load, edit, and save operations
// Tags: using block Aspose.Cells workbook disposal | load workbook Aspose.Cells C# | save workbook to FileStream Aspose.Cells | deterministic resource cleanup Aspose.Cells | modify cell value Aspose.Cells C#

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsUsingDemo
{
    // The example checks for an input XLSX file, creates one if missing, then loads the workbook inside a using block, writes a timestamp to cell C1, recalculates formulas, and saves the updated workbook to a new file via a FileStream also wrapped in a using block, ensuring both the Workbook and the stream are deterministically disposed.
    class Program
    {
        static void Main(string[] args)
        {
            // Define file paths (in the same directory as the executable)
            string inputPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "SampleInput.xlsx");
            string outputPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "SampleOutput.xlsx");

            // Ensure there is an input workbook to load.
            // If the file does not exist, create a simple workbook and save it.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found. Creating a new workbook at '{inputPath}'.");
                using (Workbook wb = new Workbook())
                {
                    Worksheet ws = wb.Worksheets[0];
                    ws.Name = "Data";
                    ws.Cells["A1"].PutValue("Hello");
                    ws.Cells["B1"].PutValue("World");
                    wb.Save(inputPath, SaveFormat.Xlsx);
                }
                Console.WriteLine("Sample input workbook created.");
            }

            try
            {
                // Load the workbook inside a using statement to guarantee disposal.
                using (Workbook workbook = new Workbook(inputPath))
                {
                    Console.WriteLine($"Workbook '{inputPath}' loaded successfully.");

                    // Access the first worksheet.
                    Worksheet sheet = workbook.Worksheets[0];

                    // Write a timestamp into cell C1.
                    sheet.Cells["C1"].PutValue($"Processed at {DateTime.Now:yyyy-MM-dd HH:mm:ss}");

                    // Optionally perform a calculation (if any formulas exist).
                    workbook.CalculateFormula();

                    // Save the workbook to a new file using a FileStream wrapped in a using statement.
                    using (FileStream fs = new FileStream(outputPath, FileMode.Create, FileAccess.Write))
                    {
                        workbook.Save(fs, SaveFormat.Xlsx);
                    }

                    Console.WriteLine($"Workbook saved to '{outputPath}'.");
                } // The workbook is disposed here, releasing all unmanaged resources.
            }
            catch (Exception ex)
            {
                // Report any errors without swallowing them.
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
