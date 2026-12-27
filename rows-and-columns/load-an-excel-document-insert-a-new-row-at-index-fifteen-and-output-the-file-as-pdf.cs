using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfExport
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input Excel file path
            string inputPath;
            if (args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
            {
                inputPath = args[0];
            }
            else
            {
                // Default file name in the same directory as the executable
                inputPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "input.xlsx");
            }

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: The input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook from the specified Excel file
                Workbook workbook = new Workbook(inputPath);

                // Access the first worksheet (you can change the index if needed)
                Worksheet worksheet = workbook.Worksheets[0];

                // Insert a new row at index 15 (zero‑based). This will push existing rows 15 and below down.
                // Using Cells.InsertRows(rowIndex, totalRows) to insert a single row.
                worksheet.Cells.InsertRows(15, 1);

                // Optional: you can put a placeholder value in the newly inserted row to verify the operation
                // worksheet.Cells[15, 0].PutValue("Inserted Row");

                // Define the output PDF file path
                string outputPdfPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "output.pdf");

                // Save the workbook as PDF using the standard Save method.
                // SaveFormat.Pdf ensures the file is written as a PDF document.
                workbook.Save(outputPdfPath, SaveFormat.Pdf);

                Console.WriteLine($"Successfully inserted a row at index 15 and saved PDF to \"{outputPdfPath}\".");
            }
            catch (Exception ex)
            {
                // Output any unexpected errors
                Console.Error.WriteLine($"An exception occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}