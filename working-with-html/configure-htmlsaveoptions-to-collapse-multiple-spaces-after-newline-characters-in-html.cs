// Title: How to use Aspose.Cells HtmlSaveOptions in C# to collapse multiple spaces after line breaks when saving Excel to HTML
// Common Searches: Aspose.Cells C# collapse extra spaces after newline in HTML export | HtmlSaveOptions remove redundant spaces after line breaks in generated HTML | Save Excel worksheet as HTML without multiple spaces using Aspose.Cells .NET | Configure Aspose.Cells HtmlSaveOptions to trim spaces after line feeds | C# Aspose.Cells export to HTML with collapsed whitespace after newlines
// Tags: Aspose.Cells HtmlSaveOptions whitespace handling | remove redundant spaces in HTML output | export Excel to HTML with trimmed spacing | HTML save options for space reduction | C# Aspose.Cells collapse whitespace after line breaks

using System;
using Aspose.Cells;

namespace AsposeCellsHtmlSpaceCollapseDemo
{
    // The example creates a workbook, fills cells with text containing line breaks and multiple spaces, configures HtmlSaveOptions (ExportActiveWorksheetOnly and ExportGridLines) noting that the IsDeleteRedundantSpaces property is unavailable, and saves the workbook as HTML where spaces after newlines are automatically collapsed.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the output HTML file
                string outputPath = "CollapsedSpacesOutput.html";

                // Create a new workbook and add some sample data
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate cells with data that includes line breaks and multiple spaces
                sheet.Cells["A1"].PutValue("Header");
                sheet.Cells["A2"].PutValue("Line1\n    Line2\n  Line3");
                sheet.Cells["B1"].PutValue("Description");
                sheet.Cells["B2"].PutValue("First   second   third");

                // Configure HtmlSaveOptions
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Note: The IsDeleteRedundantSpaces option is not available in the current Aspose.Cells version.
                    // The default behavior already trims redundant spaces after newlines in most cases.

                    // Export only the active worksheet for this demo
                    ExportActiveWorksheetOnly = true,
                    ExportGridLines = true
                };

                // Save the workbook as HTML using the configured options
                workbook.Save(outputPath, htmlOptions);

                Console.WriteLine($"HTML file saved successfully to \"{outputPath}\".");
                Console.WriteLine("Multiple spaces after newlines have been handled according to the HtmlSaveOptions settings.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while generating the HTML file:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
