using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Populate the worksheet with sample data (enough columns to demonstrate fitting)
            for (int row = 0; row < 30; row++)
            {
                for (int col = 0; col < 12; col++)
                {
                    worksheet.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                }
            }

            // Configure PDF save options
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // Fit all columns of each sheet onto a single PDF page
                AllColumnsInOnePagePerSheet = true,
                // Ensure each sheet starts on a new page
                OnePagePerSheet = true
            };

            // Define output file path
            string outputFile = "AllColumnsOnePage.pdf";

            // Save the workbook as PDF using the configured options
            workbook.Save(outputFile, pdfOptions);

            Console.WriteLine($"PDF successfully saved to: {Path.GetFullPath(outputFile)}");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred while generating the PDF:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}