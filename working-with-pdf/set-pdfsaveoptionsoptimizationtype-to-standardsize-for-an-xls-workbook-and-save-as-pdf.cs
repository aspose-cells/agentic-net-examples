using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook (in XLS format internally)
            Workbook workbook = new Workbook();

            // Populate the first worksheet with sample data
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "SampleData";
            sheet.Cells["A1"].PutValue("Item");
            sheet.Cells["B1"].PutValue("Quantity");
            sheet.Cells["A2"].PutValue("Apples");
            sheet.Cells["B2"].PutValue(10);
            sheet.Cells["A3"].PutValue("Oranges");
            sheet.Cells["B3"].PutValue(15);
            sheet.Cells["A4"].PutValue("Total");
            sheet.Cells["B4"].Formula = "=SUM(B2:B3)";

            // Calculate formulas so that the total is evaluated before saving
            workbook.CalculateFormula();

            // Configure PDF save options with Standard optimization (high print quality)
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                OptimizationType = PdfOptimizationType.Standard
            };

            // Save the workbook as a PDF file using the specified options
            string outputPath = "SampleOutput.pdf";
            workbook.Save(outputPath, pdfOptions);

            Console.WriteLine($"PDF successfully saved to '{outputPath}' with OptimizationType = Standard.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while converting the workbook to PDF:");
            Console.WriteLine(ex.Message);
        }
    }
}