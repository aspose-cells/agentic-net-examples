using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfOnePagePerSheetDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Define input and output file names
                string inputFile = "input.xlsx";
                string outputFile = "output.pdf";

                Workbook workbook;

                // If the input file exists, load it; otherwise create a sample workbook with multiple sheets
                if (File.Exists(inputFile))
                {
                    Console.WriteLine($"Loading workbook from \"{inputFile}\"...");
                    workbook = new Workbook(inputFile);
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputFile}\" not found. Creating a sample workbook with multiple worksheets.");

                    workbook = new Workbook();

                    // Worksheet 1
                    Worksheet sheet1 = workbook.Worksheets[0];
                    sheet1.Name = "FirstSheet";
                    sheet1.Cells["A1"].PutValue("First sheet - Row 1");
                    sheet1.Cells["A2"].PutValue("First sheet - Row 2");
                    sheet1.Cells["A3"].PutValue("First sheet - Row 3");

                    // Worksheet 2
                    Worksheet sheet2 = workbook.Worksheets.Add("SecondSheet");
                    sheet2.Cells["A1"].PutValue("Second sheet - Row 1");
                    sheet2.Cells["A2"].PutValue("Second sheet - Row 2");
                    sheet2.Cells["A3"].PutValue("Second sheet - Row 3");

                    // Worksheet 3
                    Worksheet sheet3 = workbook.Worksheets.Add("ThirdSheet");
                    sheet3.Cells["A1"].PutValue("Third sheet - Row 1");
                    sheet3.Cells["A2"].PutValue("Third sheet - Row 2");
                    sheet3.Cells["A3"].PutValue("Third sheet - Row 3");
                }

                // Configure PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Set OnePagePerSheet to true so each worksheet becomes a separate PDF page
                    OnePagePerSheet = true,

                    // Optional: set compliance, image quality, etc., as needed
                    // Compliance = PdfCompliance.PdfA1b,
                    // ImageQuality = 90
                };

                // Save the workbook as PDF with the configured options
                Console.WriteLine($"Saving workbook to PDF file \"{outputFile}\" with OnePagePerSheet = true...");
                workbook.Save(outputFile, pdfOptions);

                Console.WriteLine("PDF file generated successfully.");
            }
            catch (Exception ex)
            {
                // Output full exception details – do not hide failures
                Console.WriteLine("An error occurred while generating the PDF:");
                Console.WriteLine(ex.GetType().FullName);
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}