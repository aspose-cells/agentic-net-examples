// Title: Set Arial as the default font when exporting a workbook to HTML with Aspose.Cells in C#
// Common Searches: how to export Excel workbook to HTML with Arial font using Aspose.Cells C# | Aspose.Cells HtmlSaveOptions set default font name example | C# save workbook as HTML with grid lines and base64 images Aspose.Cells | change default font for HTML output in Aspose.Cells library | export spreadsheet to single HTML file with embedded images Aspose.Cells C#
// Tags: HtmlSaveOptions default font configuration | Aspose.Cells HTML export with Arial | C# export workbook to HTML with grid lines | Base64 image embedding in Aspose.Cells HTML output | set default HTML font in Aspose.Cells

using System;
using Aspose.Cells;

// The example creates a workbook, writes sample data, configures HtmlSaveOptions with DefaultFontName set to "Arial", enables grid line export and Base64 image embedding, and saves the workbook as an HTML file.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and add some sample data
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            worksheet.Cells["A1"].PutValue("Sample Text");
            worksheet.Cells["B1"].PutValue("Exported to HTML with Arial font");

            // Configure HTML save options
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
            {
                // Set the default font for the exported HTML
                DefaultFontName = "Arial",
                // Optional: keep grid lines visible
                ExportGridLines = true,
                // Optional: embed images as Base64 to keep a single HTML file
                ExportImagesAsBase64 = true
            };

            // Define output file path
            string outputFile = "ExportedWithArial.html";

            // Save the workbook as HTML using the configured options
            workbook.Save(outputFile, htmlOptions);

            Console.WriteLine($"Workbook successfully saved to '{outputFile}' with default font set to Arial.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during HTML export:");
            Console.WriteLine(ex.Message);
        }
    }
}
