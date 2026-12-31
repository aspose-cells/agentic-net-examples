using System;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;

namespace AsposeCellsHtmlValidator
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input Excel file and output HTML file
            string excelPath = "input.xlsx";
            string htmlPath = "output.html";

            try
            {
                // ------------------------------------------------------------
                // 1. Prepare a sample workbook if the input file does not exist
                // ------------------------------------------------------------
                if (!File.Exists(excelPath))
                {
                    Console.WriteLine($"Input file '{excelPath}' not found. Creating a sample workbook.");

                    Workbook sampleWb = new Workbook();
                    Worksheet sheet = sampleWb.Worksheets[0];

                    // Populate some data
                    sheet.Cells["A1"].PutValue("Product");
                    sheet.Cells["B1"].PutValue("Price");
                    sheet.Cells["A2"].PutValue("Apple");
                    sheet.Cells["B2"].PutValue(1.20);
                    sheet.Cells["A3"].PutValue("Banana");
                    sheet.Cells["B3"].PutValue(0.80);
                    sheet.Cells["A4"].PutValue("Cherry");
                    sheet.Cells["B4"].PutValue(2.50);

                    // Save the sample workbook
                    sampleWb.Save(excelPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Sample workbook saved to '{excelPath}'.");
                }

                // ------------------------------------------------------------
                // 2. Load the workbook and export it to HTML with a TableCssId prefix
                // ------------------------------------------------------------
                Workbook wb = new Workbook(excelPath);

                // Configure HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Prefix for the CSS id attribute of each exported table.
                    // The resulting id will be like "MyTest_0", "MyTest_1", etc.
                    TableCssId = "MyTest",

                    // Optional: make the HTML more readable for validation
                    ExportGridLines = true,
                    ExportImagesAsBase64 = true
                };

                // Export to HTML
                wb.Save(htmlPath, htmlOptions);
                Console.WriteLine($"Workbook exported to HTML file '{htmlPath}' with TableCssId prefix '{htmlOptions.TableCssId}'.");

                // ------------------------------------------------------------
                // 3. Validate the exported HTML: every <table> must have an id
                //    that starts with the specified prefix followed by an underscore.
                // ------------------------------------------------------------
                if (!File.Exists(htmlPath))
                {
                    Console.WriteLine($"Error: HTML file '{htmlPath}' was not created.");
                    return;
                }

                string htmlContent;
                try
                {
                    htmlContent = File.ReadAllText(htmlPath);
                }
                catch (Exception readEx)
                {
                    Console.WriteLine($"Failed to read HTML file: {readEx.Message}");
                    return;
                }

                // Find all <table> tags with an id attribute
                var tableIdMatches = Regex.Matches(
                    htmlContent,
                    @"<table[^>]*\sid\s*=\s*[""']([^""']+)[""']",
                    RegexOptions.IgnoreCase);

                if (tableIdMatches.Count == 0)
                {
                    Console.WriteLine("No <table> elements with an 'id' attribute were found in the exported HTML.");
                    return;
                }

                bool allValid = true;
                foreach (Match match in tableIdMatches)
                {
                    string idValue = match.Groups[1].Value;
                    if (!idValue.StartsWith($"{htmlOptions.TableCssId}_"))
                    {
                        Console.WriteLine($"Validation error: Table id '{idValue}' does not start with the expected prefix '{htmlOptions.TableCssId}_'.");
                        allValid = false;
                    }
                }

                if (allValid)
                {
                    Console.WriteLine("HTML validation succeeded: All <table> elements have correct TableCssId prefixes.");
                }
                else
                {
                    Console.WriteLine("HTML validation failed: See errors above.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}