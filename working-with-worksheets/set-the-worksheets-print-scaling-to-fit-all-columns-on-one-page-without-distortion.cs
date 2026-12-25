using System;
using System.IO;
using Aspose.Cells;

namespace WorksheetPrintScalingDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Determine input file path (if provided as first argument)
                string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
                string outputPath = "output.xlsx";

                Workbook workbook;

                if (File.Exists(inputPath))
                {
                    // Load existing workbook
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    // Create a new workbook with sample data
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    ws.Name = "SampleData";

                    // Populate some sample data across many columns to demonstrate scaling
                    for (int col = 0; col < 20; col++)
                    {
                        ws.Cells[0, col].PutValue($"Header {col + 1}");
                        for (int row = 1; row <= 30; row++)
                        {
                            ws.Cells[row, col].PutValue($"R{row}C{col + 1}");
                        }
                    }

                    Console.WriteLine("Created new workbook with sample data because input file was not found.");
                }

                // Access the first worksheet (or any specific worksheet you want to modify)
                Worksheet worksheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // Set print scaling to fit all columns on one page without distortion
                // ------------------------------------------------------------
                // Fit all columns on a single page while allowing rows to flow onto additional pages.
                worksheet.PageSetup.FitToPagesWide = 1;   // 1 page wide
                worksheet.PageSetup.FitToPagesTall = 0;   // 0 = automatic (no restriction on height)

                // Ensure that the scaling does not distort the content by keeping the zoom at 100%.
                worksheet.PageSetup.Zoom = 100;

                // Save the workbook with the new page setup
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved with print scaling applied to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Output any unexpected errors to the console
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}