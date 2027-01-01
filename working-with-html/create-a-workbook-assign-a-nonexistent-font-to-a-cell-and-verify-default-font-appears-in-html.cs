// Title: Export a workbook to HTML with Aspose.Cells for .NET and verify that an invalid cell font falls back to the workbook's default font
// Common Searches: c# aspose.cells export to html use workbook default font when cell font is missing | how to check that an invalid font name is ignored in aspose.cells html output | asp.net verify default font appears in html after assigning a non existent font to a cell | aspose.cells c# fallback to default font for missing fonts during html conversion | sample code to test font fallback in aspose.cells html export
// Tags: html export fallback to workbook default font aspose.cells | apply non existent font style to cell c# | set workbook default style font aspose.cells | verify font used in generated html aspose.cells | handle missing font during html conversion aspose.cells

using System;
using System.IO;
using Aspose.Cells;

// The example creates a new Workbook, sets its default font to Arial, writes text to cell A1, applies a style with a deliberately missing font name, saves the workbook as HTML, reads the generated file, and confirms that the HTML contains the default font (Arial) but not the invalid font, demonstrating font fallback behavior in Aspose.Cells for .NET.
class Program
{
    static void Main()
    {
        // Path for the temporary HTML file
        string htmlPath = Path.Combine(Path.GetTempPath(), "NonExistentFontTest.html");

        try
        {
            // 1. Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // 2. Set a known default font for the workbook (e.g., Arial)
            workbook.DefaultStyle.Font.Name = "Arial";

            // 3. Put some text into a cell
            Cell cell = sheet.Cells["A1"];
            cell.PutValue("Sample text with a non‑existent font");

            // 4. Create a style and assign a font that does NOT exist on the system
            Style style = workbook.CreateStyle();
            style.Font.Name = "NonExistentFontXYZ"; // deliberately invalid
            style.Font.Size = 14;
            cell.SetStyle(style);

            // 5. Save the workbook as HTML
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions
            {
                // Export grid lines so the output is easier to read
                ExportGridLines = true
                // Note: ExportDefaultFont property is not available in current API versions
            };
            workbook.Save(htmlPath, htmlOptions);

            // 6. Verify that the generated HTML file exists
            if (!File.Exists(htmlPath))
                throw new FileNotFoundException("HTML file was not created.", htmlPath);

            // 7. Load the generated HTML and verify the font used
            string htmlContent = File.ReadAllText(htmlPath);

            bool containsInvalidFont = htmlContent.IndexOf("NonExistentFontXYZ", StringComparison.OrdinalIgnoreCase) >= 0;
            bool containsDefaultFont = htmlContent.IndexOf("Arial", StringComparison.OrdinalIgnoreCase) >= 0;

            Console.WriteLine("HTML file generated at: " + htmlPath);
            Console.WriteLine("Contains the invalid font name? " + (containsInvalidFont ? "Yes" : "No"));
            Console.WriteLine("Contains the default font name (Arial)? " + (containsDefaultFont ? "Yes" : "No"));

            if (!containsInvalidFont && containsDefaultFont)
                Console.WriteLine("Verification succeeded: the default font is used in the HTML output.");
            else
                Console.WriteLine("Verification failed: unexpected font information found in the HTML output.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
        finally
        {
            // Optional cleanup: uncomment the line below to delete the temporary HTML file
            // if (File.Exists(htmlPath)) File.Delete(htmlPath);
        }
    }
}
