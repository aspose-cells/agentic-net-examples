// Title: Generate a single HTML file containing all worksheets using Aspose.Cells HtmlSaveOptions in C#
// Common Searches: C# Aspose.Cells export multiple worksheets to one HTML file | How to save an Excel workbook as a single HTML page with all sheets using Aspose.Cells | Aspose.Cells HtmlSaveOptions ExportActiveWorksheetOnly false example in .NET | Include gridlines and embed images as Base64 when exporting Excel to HTML with Aspose.Cells | Combine several worksheets into one HTML document using Aspose.Cells for .NET
// Tags: Aspose.Cells HtmlSaveOptions ExportActiveWorksheetOnly false | export all worksheets to single HTML file Aspose.Cells | embed images as Base64 in HTML export Aspose.Cells | preserve gridlines in Excel to HTML conversion Aspose.Cells | C# generate combined HTML from Excel workbook Aspose.Cells

using System;
using Aspose.Cells;

namespace AsposeCellsExportAllWorksheets
{
    // The example creates a workbook with two worksheets, fills them with sample data, configures HtmlSaveOptions to export all worksheets (ExportActiveWorksheetOnly = false), keep gridlines visible, and embed images as Base64, then saves the workbook as a single HTML file named AllWorksheets.html.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output HTML file
            string outputHtmlPath = "AllWorksheets.html";

            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // -------------------------------------------------
                // Populate first worksheet
                // -------------------------------------------------
                Worksheet sheet1 = workbook.Worksheets[0];
                sheet1.Name = "Products";
                sheet1.Cells["A1"].PutValue("Product");
                sheet1.Cells["B1"].PutValue("Price");
                sheet1.Cells["A2"].PutValue("Apple");
                sheet1.Cells["B2"].PutValue(1.20);
                sheet1.Cells["A3"].PutValue("Banana");
                sheet1.Cells["B3"].PutValue(0.80);

                // -------------------------------------------------
                // Add a second worksheet and populate it
                // -------------------------------------------------
                int sheet2Index = workbook.Worksheets.Add();
                Worksheet sheet2 = workbook.Worksheets[sheet2Index];
                sheet2.Name = "Sales";
                sheet2.Cells["A1"].PutValue("Month");
                sheet2.Cells["B1"].PutValue("Units Sold");
                sheet2.Cells["A2"].PutValue("January");
                sheet2.Cells["B2"].PutValue(150);
                sheet2.Cells["A3"].PutValue("February");
                sheet2.Cells["B3"].PutValue(200);

                // -------------------------------------------------
                // Configure HTML save options
                // -------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
                {
                    // Export all worksheets into a single HTML file
                    ExportActiveWorksheetOnly = false,
                    // Keep gridlines visible for better readability
                    ExportGridLines = true,
                    // Embed images as Base64 to avoid external files
                    ExportImagesAsBase64 = true
                };

                // -------------------------------------------------
                // Save the workbook as a single HTML file containing all worksheets
                // -------------------------------------------------
                workbook.Save(outputHtmlPath, htmlOptions);

                Console.WriteLine($"Workbook successfully saved to '{outputHtmlPath}' with all worksheets exported.");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing
                Console.Error.WriteLine("An error occurred while exporting the workbook to HTML:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
