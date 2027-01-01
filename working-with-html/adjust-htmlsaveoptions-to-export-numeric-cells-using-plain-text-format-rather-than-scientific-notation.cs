// Title: How to export numeric cells as plain text (no scientific notation) using Aspose.Cells HtmlSaveOptions in C#
// Common Searches: C# Aspose.Cells keep large numbers from showing scientific notation in HTML output | Aspose.Cells HtmlSaveOptions prevent scientific notation for numeric cells | apply custom number format to cells before saving as HTML with Aspose.Cells | export numeric values as plain text in HTML using Aspose.Cells .NET | disable scientific notation in Aspose.Cells HTML export C# example
// Tags: Aspose.Cells HTML number plain text export | custom numeric style Aspose.Cells C# | scientific notation suppression Aspose.Cells HTML | HtmlSaveOptions ExportGridLines numeric cells | C# workbook style plain number display | Aspose.Cells .NET HTML number formatting

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsHtmlExport
{
    // The example creates a workbook, applies a custom style with the format "0.##############################" to numeric cells, configures HtmlSaveOptions (enabling grid lines), and saves the workbook as HTML. This forces numbers to be rendered as plain text without scientific notation, even though ExportNumericAsText is unavailable in the current Aspose.Cells version.
    class Program
    {
        static void Main(string[] args)
        {
            // Output HTML file path
            string outputHtmlPath = "NumericPlainTextExport.html";

            // Create a new workbook and add sample data
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Header
            sheet.Cells["A1"].PutValue("Value");
            // Large number (avoid scientific notation by using a custom number format)
            sheet.Cells["A2"].PutValue(123456789012345.0);
            sheet.Cells["A2"].SetStyle(CreatePlainNumberStyle(workbook));
            // Small number with many decimal places
            sheet.Cells["A3"].PutValue(0.000000123456);
            sheet.Cells["A3"].SetStyle(CreatePlainNumberStyle(workbook));
            // Regular integer for comparison
            sheet.Cells["A4"].PutValue(12345);
            sheet.Cells["A4"].SetStyle(CreatePlainNumberStyle(workbook));

            // Configure HTML save options
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions
            {
                // Export grid lines for better visual comparison
                ExportGridLines = true
                // Note: ExportNumericAsText and ExportNumberFormat are not available in this version of Aspose.Cells
            };

            try
            {
                // Save the workbook to HTML using the configured options
                workbook.Save(outputHtmlPath, htmlOptions);
                Console.WriteLine($"HTML file saved successfully to \"{Path.GetFullPath(outputHtmlPath)}\".");
                Console.WriteLine("Numeric cells are exported as plain text (no scientific notation).");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while saving the HTML file:");
                Console.WriteLine(ex.Message);
            }
        }

        // Helper method to create a style that forces plain number formatting (no scientific notation)
        private static Style CreatePlainNumberStyle(Workbook workbook)
        {
            Style style = workbook.CreateStyle();
            // Use a number format that displays the full number without scientific notation
            style.Custom = "0.##############################";
            return style;
        }
    }
}
