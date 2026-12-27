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
            // 1. Create a new workbook and fill it with sample data
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            worksheet.Name = "SampleData";

            // Populate 100 rows × 10 columns with identifiable values
            for (int row = 0; row < 100; row++)
            {
                for (int col = 0; col < 10; col++)
                {
                    worksheet.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                }
            }

            // -----------------------------------------------------------------
            // 2. Freeze panes (first row and first column)
            // -----------------------------------------------------------------
            worksheet.FreezePanes(1, 1, 1, 1);

            // -----------------------------------------------------------------
            // 3. Save the workbook as PDF (frozen panes are retained by default)
            // -----------------------------------------------------------------
            string outputPdfPath = "WorkbookWithFrozenPanes.pdf";
            PdfSaveOptions pdfSaveOptions = new PdfSaveOptions();

            workbook.Save(outputPdfPath, pdfSaveOptions);
            Console.WriteLine($"PDF successfully created: {outputPdfPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}