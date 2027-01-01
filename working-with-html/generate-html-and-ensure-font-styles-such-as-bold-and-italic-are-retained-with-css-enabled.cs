// Title: Export an Excel workbook to HTML with bold headers and italic rows using Aspose.Cells HtmlSaveOptions in C#
// Common Searches: c# aspocells export workbook to html preserve bold header style | how to keep italic font formatting when saving Excel as HTML with Aspose.Cells | aspocells HtmlSaveOptions ExportWorksheetCSSSeparately example c# | generate HTML from Excel with external CSS folder using Aspose.Cells | c# save Excel as HTML with grid lines and separate resources folder
// Tags: Aspose.Cells HtmlSaveOptions HTML export with CSS separation | preserve bold and italic font styles in HTML output c# | export Excel to HTML with external resources folder Aspose.Cells | C# generate HTML workbook with grid lines using Aspose.Cells | Excel to HTML conversion retaining font formatting Aspose.Cells

using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;

namespace AsposeCellsHtmlExport
{
    // The sample creates a workbook, adds sample data, applies a bold style to the header row and an italic style to the first data row, configures HtmlSaveOptions to export worksheet CSS separately, include grid lines, and store images in an external folder, then saves the workbook as an HTML file with a companion resources directory, handling any exceptions that may occur.
    class Program
    {
        static void Main(string[] args)
        {
            // Define paths for the output files
            string outputHtmlPath = Path.Combine(Directory.GetCurrentDirectory(), "StyledWorkbook.html");
            string outputResourcesFolder = Path.Combine(Directory.GetCurrentDirectory(), "StyledWorkbook_files");

            try
            {
                // Ensure the resources folder exists
                Directory.CreateDirectory(outputResourcesFolder);

                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate some sample data
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Price");
                sheet.Cells["A2"].PutValue("Widget");
                sheet.Cells["B2"].PutValue(19.99);
                sheet.Cells["A3"].PutValue("Gadget");
                sheet.Cells["B3"].PutValue(29.99);

                // 3. Apply bold to header row
                Style headerStyle = workbook.CreateStyle();
                headerStyle.Font.IsBold = true;
                headerStyle.Font.Size = 12;
                headerStyle.Font.Color = Color.Blue;
                headerStyle.HorizontalAlignment = TextAlignmentType.Center;
                headerStyle.Pattern = BackgroundType.Solid;
                headerStyle.ForegroundColor = Color.LightYellow;

                sheet.Cells["A1"].SetStyle(headerStyle);
                sheet.Cells["B1"].SetStyle(headerStyle);

                // 4. Apply italic to the first data row
                Style italicStyle = workbook.CreateStyle();
                italicStyle.Font.IsItalic = true;
                italicStyle.Font.Size = 11;
                italicStyle.Font.Color = Color.DarkGreen;

                sheet.Cells["A2"].SetStyle(italicStyle);
                sheet.Cells["B2"].SetStyle(italicStyle);

                // 5. Configure HTML save options to retain CSS and font styles
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    ExportWorksheetCSSSeparately = true,
                    ExportGridLines = true,
                    ExportImagesAsBase64 = false
                    // ExportFontStyles, ExportImagesFolder, and ExportCssFolder are not available in the current API version
                };

                // 6. Save the workbook as HTML using the configured options
                workbook.Save(outputHtmlPath, htmlOptions);

                Console.WriteLine("HTML export completed successfully.");
                Console.WriteLine($"HTML file: {outputHtmlPath}");
                Console.WriteLine($"External resources folder: {outputResourcesFolder}");
            }
            catch (Exception ex)
            {
                // Report any errors without suppressing them
                Console.Error.WriteLine("An error occurred during HTML export:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
