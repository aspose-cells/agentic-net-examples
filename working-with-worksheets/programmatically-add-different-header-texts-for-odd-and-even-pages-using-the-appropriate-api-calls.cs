using System;
using Aspose.Cells;

namespace HeaderOddEvenDemo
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

                // Add some sample data so the sheet has content
                sheet.Cells["A1"].PutValue("Item");
                sheet.Cells["B1"].PutValue("Quantity");
                for (int i = 2; i <= 20; i++)
                {
                    sheet.Cells[$"A{i}"].PutValue($"Product {i - 1}");
                    sheet.Cells[$"B{i}"].PutValue(i * 10);
                }

                // ------------------------------------------------------------
                // Configure page setup to use different headers for odd/even pages
                // ------------------------------------------------------------
                PageSetup pageSetup = sheet.PageSetup;

                // Enable different odd/even page headers (and footers if needed)
                pageSetup.IsHFDiffOddEven = true;

                // ----- Odd page headers -----
                // Left, Center, Right for odd pages (type 0,1,2)
                pageSetup.SetHeader(0, "Odd Left Header");
                pageSetup.SetHeader(1, "Odd Center Header");
                pageSetup.SetHeader(2, "Odd Right Header");

                // ----- Even page headers -----
                // Left, Center, Right for even pages (type 3,4,5)
                pageSetup.SetHeader(3, "Even Left Header");
                pageSetup.SetHeader(4, "Even Center Header");
                pageSetup.SetHeader(5, "Even Right Header");

                // (Optional) First page header – demonstrate that it can be set independently
                pageSetup.IsHFDiffFirst = true; // enable different first page header/footer
                pageSetup.SetHeader(6, "First Page Left");
                pageSetup.SetHeader(7, "First Page Center");
                pageSetup.SetHeader(8, "First Page Right");

                // Set some additional page setup options for better printing view
                pageSetup.Orientation = PageOrientationType.Portrait;
                pageSetup.PaperSize = PaperSizeType.PaperA4;
                pageSetup.FitToPagesWide = 1;
                pageSetup.FitToPagesTall = 0; // let height be automatic

                // Save the workbook
                string outputPath = "HeaderOddEvenDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Open the file, go to Print Preview and you will see different headers on odd and even pages.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}