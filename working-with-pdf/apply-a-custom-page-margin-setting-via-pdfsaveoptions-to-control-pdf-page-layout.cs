using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;   // PdfSaveOptions

namespace AsposeCellsPdfMarginDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // 1. (Optional) Apply Aspose.Cells license if you have one.
                // ------------------------------------------------------------
                // Uncomment and set the correct path to your license file.
                //try
                //{
                //    var license = new License();
                //    license.SetLicense("Aspose.Cells.lic");
                //    Console.WriteLine("License applied successfully.");
                //}
                //catch (Exception licEx)
                //{
                //    Console.WriteLine("License could not be applied: " + licEx.Message);
                //}

                // ------------------------------------------------------------
                // 2. Create a sample workbook with some data.
                // ------------------------------------------------------------
                var workbook = new Workbook();
                var sheet = workbook.Worksheets[0];
                sheet.Name = "Demo";

                // Populate a simple table
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["C1"].PutValue("Price");

                string[] products = { "Apple", "Banana", "Cherry", "Date", "Elderberry" };
                var rnd = new Random();

                for (int i = 0; i < products.Length; i++)
                {
                    int row = i + 2; // start from row 2
                    sheet.Cells[$"A{row}"].PutValue(products[i]);
                    sheet.Cells[$"B{row}"].PutValue(rnd.Next(1, 100));
                    sheet.Cells[$"C{row}"].PutValue(Math.Round(rnd.NextDouble() * 20, 2));
                }

                // Apply a simple table style for better visual appearance
                var tableRange = sheet.Cells.CreateRange("A1", $"C{products.Length + 1}");
                var style = workbook.CreateStyle();
                style.Font.IsBold = true;
                style.ForegroundColor = System.Drawing.Color.LightGray;
                style.Pattern = BackgroundType.Solid;
                var styleFlag = new StyleFlag { FontBold = true, CellShading = true };
                tableRange.ApplyStyle(style, styleFlag);

                // ------------------------------------------------------------
                // 3. Configure custom page margins via Worksheet.PageSetup.
                // ------------------------------------------------------------
                // Margins are expressed in points (1 point = 1/72 inch).
                // Example: 0.5 inch = 36 points, 1 inch = 72 points.
                sheet.PageSetup.LeftMargin = 36;    // 0.5 inch
                sheet.PageSetup.RightMargin = 36;   // 0.5 inch
                sheet.PageSetup.TopMargin = 72;     // 1 inch
                sheet.PageSetup.BottomMargin = 72;  // 1 inch

                // Optional: force each worksheet to be saved on a separate PDF page.
                var pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = false
                };

                // ------------------------------------------------------------
                // 4. Save the workbook as PDF using the custom options.
                // ------------------------------------------------------------
                string outputPdfPath = Path.Combine(Environment.CurrentDirectory, "DemoWithCustomMargins.pdf");

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPdfPath);
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPdfPath, pdfOptions);
                Console.WriteLine($"PDF saved successfully to: {outputPdfPath}");
                Console.WriteLine("Custom margins applied (in inches):");
                Console.WriteLine($"  Left   : {sheet.PageSetup.LeftMargin / 72.0:F2}");
                Console.WriteLine($"  Right  : {sheet.PageSetup.RightMargin / 72.0:F2}");
                Console.WriteLine($"  Top    : {sheet.PageSetup.TopMargin / 72.0:F2}");
                Console.WriteLine($"  Bottom : {sheet.PageSetup.BottomMargin / 72.0:F2}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}