using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace PrintTitlesPdfDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the source Excel file. If the file does not exist we will create a sample workbook.
                string sourcePath = "input.xlsx";
                Workbook workbook;

                if (File.Exists(sourcePath))
                {
                    // Load existing workbook
                    workbook = new Workbook(sourcePath);
                    Console.WriteLine($"Loaded workbook from \"{sourcePath}\".");
                }
                else
                {
                    // Create a sample workbook with enough rows to span multiple PDF pages
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    sheet.Name = "Report";

                    // Add header rows (these will be repeated on each printed page)
                    sheet.Cells["A1"].PutValue("Product");
                    sheet.Cells["B1"].PutValue("Category");
                    sheet.Cells["C1"].PutValue("Price");
                    sheet.Cells["A2"].PutValue("Header 2 - SubTitle");
                    sheet.Cells["B2"].PutValue("");
                    sheet.Cells["C2"].PutValue("");

                    // Populate many data rows
                    for (int i = 3; i <= 200; i++)
                    {
                        sheet.Cells[$"A{i}"].PutValue($"Item {i - 2}");
                        sheet.Cells[$"B{i}"].PutValue($"Category {(i - 2) % 5 + 1}");
                        sheet.Cells[$"C{i}"].PutValue((i - 2) * 1.23);
                    }

                    Console.WriteLine("Created sample workbook with dummy data.");
                }

                // Get the first worksheet (or any specific one)
                Worksheet worksheet = workbook.Worksheets[0];

                // Set the rows that should repeat on each printed page (e.g., rows 1 and 2)
                worksheet.PageSetup.PrintTitleRows = "1:2";

                // Define a print area that includes all used cells
                // MaxDisplayRange.RefersTo returns an address like "A1:C200"
                worksheet.PageSetup.PrintArea = worksheet.Cells.MaxDisplayRange.RefersTo;

                // Configure PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Ensure that the workbook is not forced onto a single page per sheet
                    OnePagePerSheet = false,
                    // Optional: set compliance, image quality, etc.
                    Compliance = PdfCompliance.PdfA1b
                };

                // Output PDF file name
                string outputPdf = "output.pdf";

                // Save the workbook as PDF using the configured options
                workbook.Save(outputPdf, pdfOptions);

                Console.WriteLine($"Workbook successfully saved as PDF with print titles: \"{outputPdf}\"");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during processing
                Console.Error.WriteLine("An error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}