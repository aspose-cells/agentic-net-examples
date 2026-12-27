using System;
using System.IO;
using Aspose.Cells;

namespace WorksheetViewModeDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output files
            string inputPath = "input.xlsx";
            string outputPath = "output_normal_view.xlsx";

            try
            {
                Workbook workbook;

                // Load an existing workbook if it exists; otherwise create a new one
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine($"File \"{inputPath}\" not found. Creating a new workbook.");
                    workbook = new Workbook();
                    Worksheet wsNew = workbook.Worksheets[0];
                    wsNew.Name = "Sheet1";
                    wsNew.Cells["A1"].PutValue("Sample data");
                }

                // Access the first worksheet (or any specific worksheet you need)
                Worksheet worksheet = workbook.Worksheets[0];
                Console.WriteLine($"Current worksheet name: {worksheet.Name}");

                // Switch the worksheet back to normal view mode
                // 1. Disable Page Break Preview
                worksheet.IsPageBreakPreview = false;
                // 2. Ensure the view type is Normal (explicit)
                worksheet.ViewType = ViewType.NormalView;

                Console.WriteLine("Worksheet view mode set to Normal (no page break outlines).");

                // Save the workbook with the updated view mode
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}