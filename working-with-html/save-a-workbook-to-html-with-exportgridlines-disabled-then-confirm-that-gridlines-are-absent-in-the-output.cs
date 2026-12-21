// Title: Save an Aspose.Cells workbook as HTML without grid lines and verify the output in C#
// Common Searches: C# Aspose.Cells export workbook to HTML without grid lines | how to disable grid lines when saving Excel to HTML using Aspose.Cells | verify that ExportGridLines false removes borders in generated HTML with Aspose.Cells | Aspose.Cells HtmlSaveOptions ExportGridLines example in C# | check HTML file for missing cell border CSS after Aspose.Cells conversion
// Tags: Aspose.Cells HtmlSaveOptions ExportGridLines false | C# export Excel to HTML without grid lines | validate HTML output for cell border removal | Aspose.Cells HTML conversion grid line suppression | programmatic verification of HTML border absence

using System;
using System.IO;
using Aspose.Cells;

// The sample creates a workbook, populates it with data, saves it to HTML using HtmlSaveOptions with ExportGridLines set to false, and then reads the generated HTML to confirm that no CSS border styles are present, ensuring grid lines are omitted.
class Program
{
    static void Main()
    {
        try
        {
            // 1. Create a new workbook and add some sample data.
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Populate a small table.
            cells["A1"].PutValue("Product");
            cells["B1"].PutValue("Price");
            cells["A2"].PutValue("Apple");
            cells["B2"].PutValue(1.20);
            cells["A3"].PutValue("Banana");
            cells["B3"].PutValue(0.80);
            cells["A4"].PutValue("Cherry");
            cells["B4"].PutValue(2.50);

            // 2. Configure HTML save options with ExportGridLines disabled.
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions
            {
                ExportGridLines = false,          // Disable grid lines
                ExportImagesAsBase64 = true,      // Optional: embed images as base64
                ExportActiveWorksheetOnly = true // Export only the first worksheet
            };

            // 3. Save the workbook to an HTML file.
            string htmlFilePath = "WorkbookWithoutGridLines.html";
            workbook.Save(htmlFilePath, htmlOptions);
            Console.WriteLine($"Workbook saved to HTML at: {Path.GetFullPath(htmlFilePath)}");

            // 4. Verify that grid lines are absent in the generated HTML.
            string htmlContent = File.ReadAllText(htmlFilePath);

            // Simple verification: look for CSS border definitions that Aspose.Cells uses for grid lines.
            // When ExportGridLines is true, cells typically contain style like "border:1px solid #C0C0C0".
            bool containsBorderStyle = htmlContent.IndexOf("border:", StringComparison.OrdinalIgnoreCase) >= 0;

            if (containsBorderStyle)
            {
                Console.WriteLine("Verification FAILED: Grid lines were found in the HTML output.");
            }
            else
            {
                Console.WriteLine("Verification PASSED: No grid lines detected in the HTML output.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
