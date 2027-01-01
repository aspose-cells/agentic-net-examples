using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfHiddenDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Demo";

                // Populate some data
                sheet.Cells["A1"].PutValue("Visible Row/Column");
                sheet.Cells["A2"].PutValue("This row will be hidden");
                sheet.Cells["B1"].PutValue("This column will be hidden");
                sheet.Cells["B2"].PutValue("Hidden cell");

                // Hide the second row (index 1) and second column (index 1)
                sheet.Cells.Rows[1].IsHidden = true;      // Row 2 hidden
                sheet.Cells.Columns[1].IsHidden = true;   // Column B hidden

                // Configure PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = false,
                    Compliance = PdfCompliance.PdfA1b
                    // Hidden rows/columns are omitted by default in recent versions
                };

                // Define output PDF file path
                string outputPdf = "HiddenRowsColumnsDemo.pdf";

                // Save the workbook as PDF using the configured options
                workbook.Save(outputPdf, pdfOptions);

                Console.WriteLine($"PDF generated successfully: {outputPdf}");
                Console.WriteLine("Hidden rows and columns are omitted from the PDF output.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while generating the PDF:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}