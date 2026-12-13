// Title: Export all cell comments from an XLS workbook to HTML using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells export cell comments to HTML | How to include Excel comments when saving as HTML with Aspose.Cells | Aspose.Cells HtmlSaveOptions IsExportComments example code | Convert XLS file to HTML preserving comments in .NET | Generate HTML from an XLS workbook with cell notes using C#
// Tags: export comments to HTML Aspose.Cells | HtmlSaveOptions IsExportComments C# | convert XLS to HTML with comments | Aspose.Cells generate HTML from workbook | preserve Excel cell notes in HTML output

using System;
using System.IO;
using Aspose.Cells;

// The example loads an XLS workbook (creating a sample with comments if needed), enables HtmlSaveOptions.IsExportComments, and saves the file as HTML so that all cell comments are included in the generated page.
class Program
{
    static void Main(string[] args)
    {
        // Paths for input XLS and output HTML
        string inputPath = "sample.xls";
        string outputPath = "sample.html";

        // Ensure the input file exists; if not, create a workbook with comments
        if (!File.Exists(inputPath))
        {
            try
            {
                CreateSampleWorkbookWithComments(inputPath);
                Console.WriteLine($"Created sample workbook \"{inputPath}\" with comments.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create sample workbook: {ex.Message}");
                return;
            }
        }

        try
        {
            // Load the XLS workbook
            Workbook workbook = new Workbook(inputPath);

            // Configure HTML save options to export comments
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions
            {
                IsExportComments = true // Export all cell comments
            };

            // Save the workbook as HTML
            workbook.Save(outputPath, htmlOptions);
            Console.WriteLine($"Workbook successfully saved as HTML with comments to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while processing the workbook:");
            Console.WriteLine(ex.Message);
        }
    }

    /// <param name="filePath">The file path where the workbook will be saved.</param>
    private static void CreateSampleWorkbookWithComments(string filePath)
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Populate some data
            ws.Cells["A1"].PutValue("Product");
            ws.Cells["B1"].PutValue("Price");
            ws.Cells["A2"].PutValue("Apple");
            ws.Cells["B2"].PutValue(1.20);
            ws.Cells["A3"].PutValue("Banana");
            ws.Cells["B3"].PutValue(0.80);

            // Add comments to a few cells
            ws.Comments[0, 0].Note = "Header for product names";
            ws.Comments[0, 1].Note = "Header for product prices";
            ws.Comments[1, 0].Note = "First fruit item";
            ws.Comments[2, 1].Note = "Second fruit price";

            // Save as XLS (Excel 97-2003 format)
            wb.Save(filePath, SaveFormat.Excel97To2003);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error creating sample workbook: {ex.Message}");
            throw;
        }
    }
}
