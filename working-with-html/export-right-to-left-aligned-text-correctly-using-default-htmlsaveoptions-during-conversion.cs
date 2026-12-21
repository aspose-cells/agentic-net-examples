// Title: Export Arabic right‑to‑left text to HTML with Aspose.Cells default HtmlSaveOptions in C#
// Common Searches: Aspose.Cells C# export Arabic RTL text to HTML preserving direction | How to keep right‑to‑left alignment when saving Excel as HTML with Aspose.Cells | C# example for setting TextDirectionType.RightToLeft before HTML conversion | Saving a workbook to HTML using default HtmlSaveOptions while retaining RTL layout | Aspose.Cells default HTML export support for Arabic cell styling
// Tags: rtl text direction html export aspose.cells | aspose.cells default htmlsaveoptions rtl alignment | c# set TextDirectionType.RightToLeft cell style | arabic cell styling right-to-left aspose.cells | auto fit column for rtl content aspose.cells

using System;
using System.Drawing;
using Aspose.Cells;

namespace ExportRtlHtmlDemo
{
    // The sample creates a workbook, writes Arabic right‑to‑left text into a cell, applies a style that sets TextDirection to RightToLeft and aligns the text to the right, auto‑fits the column, and saves the workbook as an HTML file using Aspose.Cells' default HtmlSaveOptions, ensuring the RTL direction is preserved in the output.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];

                // Sample right‑to‑left (RTL) text (Arabic)
                string rtlText = "مرحبا بالعالم"; // "Hello World" in Arabic

                // Put the RTL text into a cell
                Cell cell = sheet.Cells["A1"];
                cell.PutValue(rtlText);

                // Create a style that enables right‑to‑left reading order
                Style rtlStyle = workbook.CreateStyle();
                rtlStyle.TextDirection = TextDirectionType.RightToLeft; // Enable RTL layout
                rtlStyle.HorizontalAlignment = TextAlignmentType.Right; // Align text to the right
                rtlStyle.VerticalAlignment = TextAlignmentType.Center;
                rtlStyle.Font.Size = 12;
                rtlStyle.Font.Color = Color.Black;

                // Apply the style to the cell
                cell.SetStyle(rtlStyle);

                // Adjust column width to see the effect clearly
                sheet.AutoFitColumn(0);

                // Save the workbook to HTML using default HtmlSaveOptions
                string htmlPath = "RtlExport.html";
                workbook.Save(htmlPath, SaveFormat.Html);

                Console.WriteLine($"Workbook successfully saved to HTML at '{htmlPath}'.");
                Console.WriteLine("Open the HTML file in a browser to verify that the text is displayed right‑to‑left.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the export process:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
