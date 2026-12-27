using System;
using Aspose.Cells;

namespace FitToPagesDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet and give it a name
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Demo";

                // Populate sample data in column A
                for (int i = 0; i < 50; i++)
                {
                    sheet.Cells[i, 0].PutValue($"Row {i + 1}");
                }

                // Configure page setup for a single‑column layout
                PageSetup pageSetup = sheet.PageSetup;
                pageSetup.FitToPagesWide = 1; // fit to 1 page wide
                pageSetup.FitToPagesTall = 2; // fit to 2 pages tall

                // Save the workbook
                string outputPath = "FitToPagesDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine($"FitToPagesWide = {pageSetup.FitToPagesWide}, FitToPagesTall = {pageSetup.FitToPagesTall}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while creating the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}