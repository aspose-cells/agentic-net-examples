using System;
using System.IO;
using Aspose.Cells;

namespace IconSetHtmlExport
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Load an existing workbook that contains an IconSet rule,
                //    or create a simple workbook if the template is missing.
                // -----------------------------------------------------------------
                string templatePath = "IconSetTemplate.xlsx";
                Workbook workbook;

                if (File.Exists(templatePath))
                {
                    // Load the workbook with predefined IconSet conditional formatting.
                    workbook = new Workbook(templatePath);
                }
                else
                {
                    // Create a new workbook with sample data (no IconSet applied).
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    Cells cells = sheet.Cells;

                    cells["A1"].PutValue("Score");
                    cells["A2"].PutValue(95);
                    cells["A3"].PutValue(70);
                    cells["A4"].PutValue(55);
                    cells["A5"].PutValue(30);
                    cells["A6"].PutValue(85);
                    cells["A7"].PutValue(40);
                    cells["A8"].PutValue(20);
                    cells["A9"].PutValue(60);
                    cells["A10"].PutValue(10);
                }

                // -----------------------------------------------------------------
                // 2. Configure HTML save options.
                //    ExportConditionalFormatting is not required; conditional
                //    formatting (including IconSet) is exported by default.
                // -----------------------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
                {
                    ExportActiveWorksheetOnly = true,
                    ExportGridLines = true
                };

                // -----------------------------------------------------------------
                // 3. Save the workbook as HTML.
                // -----------------------------------------------------------------
                string outputHtmlPath = "IconSetExport.html";
                workbook.Save(outputHtmlPath, htmlOptions);

                Console.WriteLine($"Workbook successfully saved as HTML at: {outputHtmlPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}