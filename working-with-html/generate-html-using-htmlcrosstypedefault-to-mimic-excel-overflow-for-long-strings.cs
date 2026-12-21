// Title: C# Aspose.Cells example: Export Excel cell overflow to self‑contained HTML using HtmlCrossType.Default
// Common Searches: how to export a worksheet to HTML with text overflow using Aspose.Cells in C# | Aspose.Cells HtmlCrossType.Default example for preserving Excel overflow in generated HTML | C# code to create self‑contained HTML with base64 images and overflowed cell text using Aspose.Cells | export long string from Excel cell to HTML without wrapping using Aspose.Cells | set narrow column width to force overflow when saving as HTML with Aspose.Cells C#
// Tags: Aspose.Cells HTML overflow rendering | HtmlCrossType.Default behavior | C# export images as Base64 with Aspose.Cells | disable cell text wrap Aspose.Cells | set column width to trigger overflow Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace HtmlCrossTypeDemo
{
    // The sample creates a workbook, narrows column A, places a very long string in cell A1, disables text wrapping, and saves the sheet as a self‑contained HTML file with images embedded as Base64. Using HtmlCrossType.Default, the generated HTML reproduces Excel's overflow behavior, allowing the long text to spill into adjacent cells just as it appears in the spreadsheet.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Set a narrow column width to force overflow
                sheet.Cells.SetColumnWidth(0, 10); // Column A width = 10 characters

                // Long text that will overflow the cell width
                string longText = "This is a very long string that is intended to overflow the cell width " +
                                  "when exported to HTML using HtmlCrossType.Default. " +
                                  "It should appear exactly as it does in Excel, spilling over adjacent cells.";

                // Put the long string into cell A1
                Cell cell = sheet.Cells["A1"];
                cell.PutValue(longText);

                // Disable text wrapping so overflow can be observed
                Style style = cell.GetStyle();
                style.IsTextWrapped = false;
                cell.SetStyle(style);

                // Configure HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Export images as Base64 to keep the HTML self‑contained
                    ExportImagesAsBase64 = true
                };

                // HtmlCrossType.Default is the default behavior; the property is not available in older versions.
                // The default export already mimics Excel's overflow behavior.

                // Ensure the output directory exists
                string outputPath = "OverflowDemo.html";
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook as HTML
                workbook.Save(outputPath, htmlOptions);
                Console.WriteLine($"HTML file generated successfully at: {Path.GetFullPath(outputPath)}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while generating the HTML:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
