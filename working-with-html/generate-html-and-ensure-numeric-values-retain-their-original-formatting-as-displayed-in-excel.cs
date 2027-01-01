// Title: Convert an Excel workbook to HTML while preserving custom numeric formats with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells export Excel to HTML keep thousand separator formatting | How to retain currency and decimal number formats when saving workbook as HTML using Aspose.Cells | Aspose.Cells HtmlSaveOptions preserve custom number formats in generated HTML | Export Excel formulas as calculated values with original formatting to HTML in .NET | Generate HTML from Excel with Aspose.Cells while maintaining number formatting
// Tags: Aspose.Cells HTML export numeric formatting | C# preserve number format in HTML conversion | HtmlSaveOptions numeric style preservation | Excel to HTML currency format Aspose | thousand separator export Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The sample program loads or creates an Excel workbook, applies custom numeric styles such as thousand separators, two‑decimal precision, and currency formatting, calculates formulas, and then saves the workbook as HTML using HtmlSaveOptions, ensuring the original numeric formatting is retained in the output HTML.
class Program
{
    static void Main(string[] args)
    {
        try
        {
            // Determine input and output file paths
            string inputPath = args.Length > 0 ? args[0] : "SampleInput.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "Output.html";

            Workbook workbook;

            if (File.Exists(inputPath))
            {
                // Load the workbook from the supplied file
                Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                workbook = new Workbook(inputPath);
            }
            else
            {
                // Create a sample workbook with numeric values and explicit formatting
                Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook...");

                workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "SampleData";

                // Populate numeric data
                sheet.Cells["A1"].PutValue("Item");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["C1"].PutValue("Price");
                sheet.Cells["D1"].PutValue("Total");

                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(1500);
                sheet.Cells["C2"].PutValue(0.75);
                sheet.Cells["D2"].Formula = "=B2*C2";

                sheet.Cells["A3"].PutValue("Orange");
                sheet.Cells["B3"].PutValue(2300);
                sheet.Cells["C3"].PutValue(0.60);
                sheet.Cells["D3"].Formula = "=B3*C3";

                // Apply number formats that you want to preserve in HTML
                // Quantity – integer with thousand separator
                Style qtyStyle = workbook.CreateStyle();
                qtyStyle.Custom = "#,##0";
                sheet.Cells["B2"].SetStyle(qtyStyle);
                sheet.Cells["B3"].SetStyle(qtyStyle);

                // Price – two decimal places
                Style priceStyle = workbook.CreateStyle();
                priceStyle.Custom = "0.00";
                sheet.Cells["C2"].SetStyle(priceStyle);
                sheet.Cells["C3"].SetStyle(priceStyle);

                // Total – currency format
                Style totalStyle = workbook.CreateStyle();
                totalStyle.Custom = "$#,##0.00";
                sheet.Cells["D2"].SetStyle(totalStyle);
                sheet.Cells["D3"].SetStyle(totalStyle);

                // Calculate formulas so that the values are available before export
                workbook.CalculateFormula();

                // Save the sample workbook (optional, for inspection)
                workbook.Save(inputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Sample workbook saved to \"{inputPath}\".");
            }

            // Configure HTML save options (default options already retain numeric formatting)
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
            {
                // Export the whole workbook (set to false to export only the active sheet)
                ExportActiveWorksheetOnly = false
            };

            // Perform the conversion
            Console.WriteLine($"Saving workbook as HTML to \"{outputPath}\"...");
            workbook.Save(outputPath, htmlOptions);
            Console.WriteLine("HTML export completed successfully.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"Error: {ex.Message}");
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}
