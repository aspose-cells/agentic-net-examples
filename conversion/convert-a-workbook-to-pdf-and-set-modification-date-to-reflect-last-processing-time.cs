// Title: Convert an Excel workbook to PDF and set the PDF creation timestamp with Aspose.Cells for .NET (C#)
// Common Searches: c# aspso cells convert xlsx to pdf and set pdf creation date | how to assign CreatedTime metadata when saving workbook as pdf using Aspose.Cells | example of setting pdf timestamp during excel to pdf conversion with Aspose.Cells in c# | programmatically set pdf modification time while converting excel workbook to pdf | save excel file as pdf with current processing timestamp using Aspose.Cells .net
// Tags: Aspose.Cells PdfSaveOptions CreatedTime | Excel to PDF conversion C# | set PDF metadata timestamp Aspose.Cells | Workbook.Save with PDF options | PDF creation date programmatic C# | Aspose.Cells conversion with metadata

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

// The sample loads an existing .xlsx file or creates a new workbook, calculates any formulas, configures PdfSaveOptions to assign DateTime.Now to the PDF's CreatedTime metadata, and saves the workbook as a PDF while outputting status messages.
class Program
{
    static void Main(string[] args)
    {
        // Paths for input workbook and output PDF
        string inputPath = "input.xlsx";
        string outputPath = "output.pdf";

        // Load existing workbook or create a new one if the file does not exist
        Workbook workbook;
        if (File.Exists(inputPath))
        {
            try
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook: {ex.Message}");
                return;
            }
        }
        else
        {
            // Create a simple workbook with some sample data
            workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "SampleData";

            sheet.Cells["A1"].PutValue("Item");
            sheet.Cells["B1"].PutValue("Quantity");
            sheet.Cells["A2"].PutValue("Apples");
            sheet.Cells["B2"].PutValue(10);
            sheet.Cells["A3"].PutValue("Oranges");
            sheet.Cells["B3"].PutValue(15);
            sheet.Cells["A5"].PutValue("Total");
            sheet.Cells["B5"].Formula = "=SUM(B2:B3)";

            // Calculate formulas so that the total is evaluated before saving
            workbook.CalculateFormula();

            Console.WriteLine("Created a new workbook with sample data.");
        }

        // Configure PDF save options
        PdfSaveOptions pdfOptions = new PdfSaveOptions();

        // Set the PDF document's creation/modification time to the current processing time
        // Aspose.Cells uses the CreatedTime property for the PDF metadata date fields.
        pdfOptions.CreatedTime = DateTime.Now;

        // (Optional) You can set additional PDF options here, e.g. compliance, one page per sheet, etc.
        // pdfOptions.Compliance = PdfCompliance.PdfA1b;
        // pdfOptions.OnePagePerSheet = true;

        // Save the workbook as PDF with the specified options
        try
        {
            workbook.Save(outputPath, pdfOptions);
            Console.WriteLine($"Workbook successfully converted to PDF: \"{outputPath}\"");
            Console.WriteLine($"PDF metadata CreatedTime set to: {pdfOptions.CreatedTime:u}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error during PDF conversion: {ex.Message}");
        }
    }
}
