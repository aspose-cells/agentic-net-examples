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
            // 1. Create a workbook and populate it with sample data
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "SampleData";

            // Header row (will be repeated on each PDF page)
            sheet.Cells["A1"].PutValue("Row/Col");
            sheet.Cells["B1"].PutValue("Column 1");
            sheet.Cells["C1"].PutValue("Column 2");
            sheet.Cells["D1"].PutValue("Column 3");
            sheet.Cells["E1"].PutValue("Column 4");

            // Fill 200 rows of data
            for (int row = 2; row <= 201; row++)
            {
                // First column (will be repeated on each PDF page)
                sheet.Cells[row, 0].PutValue($"Row {row - 1}");

                // Sample numeric data
                sheet.Cells[row, 1].PutValue(row * 10);
                sheet.Cells[row, 2].PutValue(row * 20);
                sheet.Cells[row, 3].PutValue(row * 30);
                sheet.Cells[row, 4].PutValue(row * 40);
            }

            // -----------------------------------------------------------------
            // 2. Configure page setup to repeat the first row and first column
            // -----------------------------------------------------------------
            // Repeat header row on every printed page
            sheet.PageSetup.PrintTitleRows = "$1:$1";
            // Repeat first column on every printed page
            sheet.PageSetup.PrintTitleColumns = "$A:$A";
            // Include row and column headings (A, B, … and 1, 2, …) on each page
            sheet.PageSetup.PrintHeadings = true;

            // -----------------------------------------------------------------
            // 3. Set PDF save options (e.g., PDF/A compliance)
            // -----------------------------------------------------------------
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // Optional: set PDF/A compliance (demonstrates additional option usage)
                Compliance = PdfCompliance.PdfA1b
            };

            // -----------------------------------------------------------------
            // 4. Save the workbook as PDF
            // -----------------------------------------------------------------
            string outputFile = "Workbook_With_Headings.pdf";
            workbook.Save(outputFile, pdfOptions);

            Console.WriteLine($"PDF successfully created: {outputFile}");
        }
        catch (Exception ex)
        {
            // Explicitly report any failure – never hide errors
            Console.Error.WriteLine("An error occurred while generating the PDF:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}