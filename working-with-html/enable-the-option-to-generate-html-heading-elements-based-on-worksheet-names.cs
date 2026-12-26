using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsHtmlHeadingDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output HTML file
            const string outputHtmlPath = "WorkbookWithHeadings.html";

            // -----------------------------------------------------------------
            // 1. Create a new workbook and add some worksheets with custom names
            // -----------------------------------------------------------------
            Workbook workbook;
            try
            {
                workbook = new Workbook();
            }
            catch (Exception ex)
            {
                Console.WriteLine("Failed to create workbook: " + ex.Message);
                return;
            }

            // Rename the default worksheet
            Worksheet sheet1 = workbook.Worksheets[0];
            sheet1.Name = "SalesReport";

            // Add a second worksheet and obtain its reference
            int sheet2Index;
            try
            {
                sheet2Index = workbook.Worksheets.Add();
            }
            catch (Exception ex)
            {
                Console.WriteLine("Failed to add second worksheet: " + ex.Message);
                return;
            }
            Worksheet sheet2 = workbook.Worksheets[sheet2Index];
            sheet2.Name = "Inventory";

            // Populate data in the first worksheet
            sheet1.Cells["A1"].PutValue("Product");
            sheet1.Cells["B1"].PutValue("Quantity");
            sheet1.Cells["A2"].PutValue("Laptop");
            sheet1.Cells["B2"].PutValue(120);
            sheet1.Cells["A3"].PutValue("Smartphone");
            sheet1.Cells["B3"].PutValue(340);

            // Populate data in the second worksheet
            sheet2.Cells["A1"].PutValue("Item");
            sheet2.Cells["B1"].PutValue("Stock");
            sheet2.Cells["A2"].PutValue("Desk");
            sheet2.Cells["B2"].PutValue(45);
            sheet2.Cells["A3"].PutValue("Chair");
            sheet2.Cells["B3"].PutValue(78);

            // -----------------------------------------------------------------
            // 2. Configure HTML save options to generate heading elements (h1) 
            //    based on worksheet names.
            // -----------------------------------------------------------------
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions
            {
                // Ensure all worksheets are exported into a single HTML file.
                ExportActiveWorksheetOnly = false,

                // Optional: make the output more readable by not separating CSS.
                ExportWorksheetCSSSeparately = false
            };

            // -----------------------------------------------------------------
            // 3. Save the workbook as HTML using the configured options.
            // -----------------------------------------------------------------
            try
            {
                // Ensure the directory for the output file exists
                string outputDir = Path.GetDirectoryName(outputHtmlPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputHtmlPath, htmlOptions);
                Console.WriteLine($"Workbook successfully saved to HTML at: {outputHtmlPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error while saving HTML: " + ex.Message);
                return;
            }

            // -----------------------------------------------------------------
            // 4. Verify that the heading elements exist by reading the file.
            // -----------------------------------------------------------------
            try
            {
                if (!File.Exists(outputHtmlPath))
                {
                    Console.WriteLine("Generated HTML file not found.");
                    return;
                }

                string htmlContent = File.ReadAllText(outputHtmlPath);
                Console.WriteLine("\n--- Sample of generated HTML (first 300 characters) ---");
                Console.WriteLine(htmlContent.Substring(0, Math.Min(300, htmlContent.Length)));
                Console.WriteLine("\nCheck the HTML source for <h1> tags containing the worksheet names.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error while reading generated HTML: " + ex.Message);
            }
        }
    }
}