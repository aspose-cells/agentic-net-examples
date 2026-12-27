using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.LowCode;

namespace AsposeCellsHtmlHeaderDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output files.
            string inputPath = "input.xlsx";
            string outputPath = "output.html";

            try
            {
                // Load the workbook. If the input file does not exist, create a sample workbook.
                Workbook workbook;
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook.");
                    workbook = CreateSampleWorkbook();
                }

                // Configure HTML save options.
                // ExportWorksheetHeaders (adds <h1> with sheet name) is not available in the current version,
                // but the default behavior already includes the worksheet name as a heading.
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
                {
                    ExportActiveWorksheetOnly = false,   // Export all worksheets.
                    ExportGridLines = true,              // Keep grid lines for readability.
                    ExportImagesAsBase64 = true          // Embed images directly.
                };

                // Save using the standard HtmlSaveOptions.
                Console.WriteLine($"Saving workbook to HTML at \"{outputPath}\"...");
                workbook.Save(outputPath, htmlOptions);
                Console.WriteLine("HTML file saved successfully (standard options).");

                // Demonstrate saving with Low‑Code API.
                string lowCodeOutput = "output_lowcode.html";
                LowCodeHtmlSaveOptions lowCodeOptions = new LowCodeHtmlSaveOptions
                {
                    SaveFormat = SaveFormat.Html,
                    HtmlOptions = htmlOptions // Re‑use the same HtmlSaveOptions instance.
                };

                Console.WriteLine($"Saving workbook to HTML using Low‑Code options at \"{lowCodeOutput}\"...");
                workbook.Save(lowCodeOutput, lowCodeOptions.HtmlOptions);
                Console.WriteLine("HTML file saved successfully (Low‑Code options).");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Creates a sample workbook with three worksheets and some data.
        /// </summary>
        /// <returns>A populated Workbook instance.</returns>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();

            // Worksheet 1
            Worksheet ws1 = wb.Worksheets[0];
            ws1.Name = "Sales";
            ws1.Cells["A1"].PutValue("Product");
            ws1.Cells["B1"].PutValue("Quantity");
            ws1.Cells["A2"].PutValue("Apple");
            ws1.Cells["B2"].PutValue(120);
            ws1.Cells["A3"].PutValue("Banana");
            ws1.Cells["B3"].PutValue(85);

            // Worksheet 2
            Worksheet ws2 = wb.Worksheets.Add("Inventory");
            ws2.Cells["A1"].PutValue("Item");
            ws2.Cells["B1"].PutValue("Stock");
            ws2.Cells["A2"].PutValue("Laptop");
            ws2.Cells["B2"].PutValue(15);
            ws2.Cells["A3"].PutValue("Mouse");
            ws2.Cells["B3"].PutValue(57);

            // Worksheet 3
            Worksheet ws3 = wb.Worksheets.Add("Summary");
            ws3.Cells["A1"].PutValue("Report Date");
            ws3.Cells["B1"].PutValue(DateTime.Now.ToString("yyyy-MM-dd"));
            ws3.Cells["A2"].PutValue("Prepared By");
            ws3.Cells["B2"].PutValue(Environment.UserName);

            return wb;
        }
    }
}