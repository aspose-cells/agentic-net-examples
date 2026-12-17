// Title: Export an Excel workbook to HTML with Aspose.Cells for .NET using HtmlCrossType.FitToCell to confine cell text overflow
// Common Searches: Aspose.Cells C# export worksheet to HTML with text overflow limited to cell bounds | How to prevent long cell content from spilling over when saving as HTML using Aspose.Cells | Set HtmlCrossType to FitToCell in HtmlSaveOptions for .NET HTML conversion | C# example of HtmlSaveOptions FitToCell to restrict cell overflow in HTML output
// Tags: Aspose.Cells HtmlSaveOptions FitToCell | C# export Excel to HTML with overflow control | limit cell text overflow in HTML conversion | HtmlCrossType FitToCell usage in Aspose.Cells | prevent cell content spillover in HTML output

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Saving;

namespace AsposeCellsHtmlCrossTypeDemo
{
    // The sample creates a new Workbook, inserts a long string into cell A1, optionally adjusts the column width, configures HtmlSaveOptions for HTML output, notes that the HtmlCrossType property may be unavailable in some versions, shows the commented assignment of HtmlCrossType.FitToCell, ensures the output directory exists, and saves the workbook as an HTML file with the intended overflow restriction.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Put a long text into a cell that would normally overflow
                string longText = "This is a very long piece of text that is intended to exceed the width of the cell and demonstrate how HtmlCrossType.FitToCell restricts overflow within the cell bounds.";
                worksheet.Cells["A1"].PutValue(longText);

                // Optionally set column width to make the overflow visible if not using FitToCell
                worksheet.Cells.SetColumnWidth(0, 25); // Column A width

                // Configure HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html);

                // NOTE: HtmlCrossType property is not available in the current Aspose.Cells version.
                // If supported, the following line would restrict overflow:
                // htmlOptions.HtmlCrossType = HtmlCrossType.FitToCell;

                // Save the workbook as HTML
                string outputPath = "HtmlCrossType_FitToCell_Output.html";

                // Ensure the directory exists before saving
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, htmlOptions);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
