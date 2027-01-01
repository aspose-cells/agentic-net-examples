using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

class Program
{
    static void Main(string[] args)
    {
        try
        {
            // Determine the input workbook path (can be supplied as first argument)
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = "output.pdf";

            Workbook workbook;

            if (File.Exists(inputPath))
            {
                // Load existing workbook
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            else
            {
                // Create a sample workbook with multiple worksheets
                workbook = new Workbook();
                Worksheet sheet1 = workbook.Worksheets[0];
                sheet1.Name = "FirstSheet";
                sheet1.Cells["A1"].PutValue("Data in first sheet");
                for (int i = 2; i <= 30; i++)
                    sheet1.Cells[$"A{i}"].PutValue($"Row {i - 1}");

                Worksheet sheet2 = workbook.Worksheets.Add("SecondSheet");
                sheet2.Cells["A1"].PutValue("Data in second sheet");
                for (int i = 2; i <= 20; i++)
                    sheet2.Cells[$"A{i}"].PutValue($"Item {i - 1}");

                Worksheet sheet3 = workbook.Worksheets.Add("ThirdSheet");
                sheet3.Cells["A1"].PutValue("Data in third sheet");
                for (int i = 2; i <= 15; i++)
                    sheet3.Cells[$"A{i}"].PutValue($"Value {i - 1}");

                Console.WriteLine("Created sample workbook with three worksheets.");
            }

            // Configure PDF save options
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // Each worksheet will be rendered on a single page
                OnePagePerSheet = true,

                // Ensure each worksheet starts on a new page (default behavior)
                // No additional property needed; OnePagePerSheet already forces one page per sheet.
                // However, we can explicitly set the SheetSet to All to include every sheet.
                SheetSet = SheetSet.All
            };

            // Save the workbook to PDF
            workbook.Save(outputPath, pdfOptions);
            Console.WriteLine($"Workbook successfully saved to PDF as \"{outputPath}\" with OnePagePerSheet enabled.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred during PDF conversion:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}