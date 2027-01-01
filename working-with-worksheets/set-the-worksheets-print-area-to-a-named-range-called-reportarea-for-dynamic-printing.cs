using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Saving;

namespace SetPrintAreaToNamedRange
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Define output directory relative to the executable directory
                string outputDirectory = Path.Combine(Directory.GetCurrentDirectory(), "Output");
                Directory.CreateDirectory(outputDirectory);

                string excelPath = Path.Combine(outputDirectory, "ReportWorkbook.xlsx");
                string pdfPath = Path.Combine(outputDirectory, "ReportWorkbook.pdf");

                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Sheet1";

                // 2. Populate some sample data (A1:D10)
                for (int row = 0; row < 10; row++)
                {
                    for (int col = 0; col < 4; col++)
                    {
                        sheet.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                    }
                }

                // 3. Define a named range called "ReportArea" that covers A1:D10
                // Use the NameCollection.Add overload that takes only the name,
                // then set the RefersTo property.
                string namedRangeRef = $"='{sheet.Name}'!$A$1:$D$10";
                int nameIndex = workbook.Worksheets.Names.Add("ReportArea");
                Name reportArea = workbook.Worksheets.Names[nameIndex];
                reportArea.RefersTo = namedRangeRef;

                // 4. Set the worksheet's print area to the named range
                sheet.PageSetup.PrintArea = reportArea.RefersTo;

                // 5. Save the workbook to verify the print area is stored
                workbook.Save(excelPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to: {excelPath}");

                // 6. Export to PDF – the PDF export respects the PrintArea automatically
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true // optional, makes output clearer for the demo
                };
                workbook.Save(pdfPath, pdfOptions);
                Console.WriteLine($"PDF exported to: {pdfPath}");

                // 7. Expand the named range to include column E (A1:E10) and update the print area
                string expandedRef = $"='{sheet.Name}'!$A$1:$E$10";
                reportArea.RefersTo = expandedRef;
                sheet.PageSetup.PrintArea = reportArea.RefersTo;

                // Save the updated workbook and PDF
                string updatedExcelPath = Path.Combine(outputDirectory, "ReportWorkbook_Updated.xlsx");
                string updatedPdfPath = Path.Combine(outputDirectory, "ReportWorkbook_Updated.pdf");

                workbook.Save(updatedExcelPath, SaveFormat.Xlsx);
                workbook.Save(updatedPdfPath, pdfOptions);

                Console.WriteLine($"Updated workbook saved to: {updatedExcelPath}");
                Console.WriteLine($"Updated PDF saved to: {updatedPdfPath}");
            }
            catch (Exception ex)
            {
                // Output full exception details for debugging
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.GetType().FullName);
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}