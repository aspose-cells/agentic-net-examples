using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a workbook and populate it with sample data.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "SampleData";

            sheet.Cells["A1"].PutValue("Product");
            sheet.Cells["B1"].PutValue("Quantity");
            sheet.Cells["A2"].PutValue("Apples");
            sheet.Cells["B2"].PutValue(10);
            sheet.Cells["A3"].PutValue("Oranges");
            sheet.Cells["B3"].PutValue(15);
            sheet.Cells["A4"].PutValue("Bananas");
            sheet.Cells["B4"].PutValue(7);

            // -----------------------------------------------------------------
            // 2. Hide gridlines in the worksheet to produce a grid‑free PDF.
            // -----------------------------------------------------------------
            sheet.IsGridlinesVisible = false;

            // -----------------------------------------------------------------
            // 3. Save the workbook as a PDF using default options.
            // -----------------------------------------------------------------
            PdfSaveOptions pdfOptions = new PdfSaveOptions();

            string outputFile = "GridFree.pdf";
            workbook.Save(outputFile, pdfOptions);

            Console.WriteLine($"PDF generated successfully: {outputFile}");
        }
        catch (Exception ex)
        {
            // Report any errors without suppressing them.
            Console.WriteLine("An error occurred while generating the PDF:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}