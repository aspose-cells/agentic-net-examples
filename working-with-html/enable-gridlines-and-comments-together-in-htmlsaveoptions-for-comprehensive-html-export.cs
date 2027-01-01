// Title: How to export an Excel worksheet to HTML with gridlines and cell comments using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export worksheet to HTML with gridlines visible | Include cell comments when saving Excel as HTML using Aspose.Cells .NET | Enable both gridlines and comments in HtmlSaveOptions Aspose.Cells | C# code to generate HTML from a workbook preserving gridlines and comments | Aspose.Cells HtmlSaveOptions ExportGridLines true and export comments
// Tags: Aspose.Cells HtmlSaveOptions ExportGridLines | Aspose.Cells export cell comments to HTML | C# export Excel worksheet to HTML with gridlines | HTML output with inline CSS using Aspose.Cells | Aspose.Cells embed images as Base64 in HTML export

using System;
using Aspose.Cells;

// The example creates a workbook, adds sample data and cell comments, configures HtmlSaveOptions to export gridlines, embed images as Base64, keep CSS inline, and then saves the workbook as an HTML file that includes both gridlines and the cell comments.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook and obtain the first worksheet.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            worksheet.Name = "SampleData";

            // -----------------------------------------------------------------
            // 2. Populate some sample data.
            // -----------------------------------------------------------------
            worksheet.Cells["A1"].PutValue("Product");
            worksheet.Cells["B1"].PutValue("Price");
            worksheet.Cells["A2"].PutValue("Apple");
            worksheet.Cells["B2"].PutValue(1.99);
            worksheet.Cells["A3"].PutValue("Banana");
            worksheet.Cells["B3"].PutValue(0.99);
            worksheet.Cells["A4"].PutValue("Cherry");
            worksheet.Cells["B4"].PutValue(2.49);

            // -----------------------------------------------------------------
            // 3. Add comments to a couple of cells.
            // -----------------------------------------------------------------
            // Comment on cell A2
            int commentIndexA2 = worksheet.Comments.Add("A2");
            Comment commentA2 = worksheet.Comments[commentIndexA2];
            commentA2.Author = "John Doe";
            commentA2.Note = "Top selling fruit";

            // Comment on cell B3
            int commentIndexB3 = worksheet.Comments.Add("B3");
            Comment commentB3 = worksheet.Comments[commentIndexB3];
            commentB3.Author = "Jane Smith";
            commentB3.Note = "Seasonal discount";

            // -----------------------------------------------------------------
            // 4. Configure HtmlSaveOptions to export gridlines (comments are exported by default).
            // -----------------------------------------------------------------
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions
            {
                // Export gridlines so the HTML mirrors the Excel view.
                ExportGridLines = true,

                // Export only the active worksheet (optional, but keeps the output tidy).
                ExportActiveWorksheetOnly = true,

                // Keep CSS in the same file for a single‑file output.
                ExportWorksheetCSSSeparately = false,

                // Embed images as Base64 to avoid external files.
                ExportImagesAsBase64 = true
            };

            // -----------------------------------------------------------------
            // 5. Save the workbook to an HTML file using the configured options.
            // -----------------------------------------------------------------
            string outputFile = "Workbook_With_Gridlines_And_Comments.html";
            workbook.Save(outputFile, htmlOptions);

            Console.WriteLine($"HTML export completed successfully. File saved at: {outputFile}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during HTML export:");
            Console.WriteLine(ex.Message);
        }
    }
}
