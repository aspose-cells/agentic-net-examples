using System;
using Aspose.Cells;

namespace AutomaticPageBreaksDemo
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
                sheet.Name = "DataSheet";

                // Populate the worksheet with enough rows to require page breaks when printed
                const int totalRows = 200;
                for (int row = 0; row < totalRows; row++)
                {
                    // Example data: Row number and a sample text
                    sheet.Cells[row, 0].PutValue($"Row {row + 1}");
                    sheet.Cells[row, 1].PutValue("Sample data for automatic page break demonstration.");
                }

                // ------------------------------------------------------------
                // Configure automatic page breaks based on content height
                // ------------------------------------------------------------
                // Automatic page breaks are enabled by setting FitToPagesTall to 0
                sheet.PageSetup.FitToPagesWide = 1; // Fit width to one page
                sheet.PageSetup.FitToPagesTall = 0; // Height unrestricted, automatic breaks

                // Optional: Define a print area that covers all populated cells
                sheet.PageSetup.PrintArea = $"A1:B{totalRows}";

                // Optional: Set orientation and margins for better visual testing
                sheet.PageSetup.Orientation = PageOrientationType.Portrait;
                sheet.PageSetup.LeftMargin = 0.5;
                sheet.PageSetup.RightMargin = 0.5;
                sheet.PageSetup.TopMargin = 0.5;
                sheet.PageSetup.BottomMargin = 0.5;

                // Save the workbook as an Excel file (to verify the settings)
                string excelPath = "AutomaticPageBreaksDemo.xlsx";
                workbook.Save(excelPath, SaveFormat.Xlsx);
                Console.WriteLine($"Excel file saved: {excelPath}");

                // Save the workbook as PDF to see the actual page breaks
                string pdfPath = "AutomaticPageBreaksDemo.pdf";
                workbook.Save(pdfPath, SaveFormat.Pdf);
                Console.WriteLine($"PDF file saved (with automatic page breaks): {pdfPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}