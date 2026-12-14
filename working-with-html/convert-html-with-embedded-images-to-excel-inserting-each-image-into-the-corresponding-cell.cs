// Title: Convert an HTML file with embedded images to an Excel workbook and anchor each image to its cell using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells load HTML and preserve images in the generated XLSX | how to anchor pictures to cells when converting HTML to Excel with Aspose.Cells | Aspose.Cells HtmlLoadOptions extract embedded images from HTML in C# | set picture placement to MoveAndSize after loading HTML with Aspose.Cells | convert HTML containing <img> tags to Excel while keeping layout using Aspose.Cells
// Tags: HTML to XLSX conversion with embedded images Aspose.Cells | Aspose.Cells picture placement MoveAndSize C# | HtmlLoadOptions image extraction Aspose.Cells | anchor pictures to Excel cells using Aspose.Cells | C# convert HTML containing <img> tags to Excel workbook

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The sample loads an HTML file with Aspose.Cells HtmlLoadOptions, automatically extracts embedded <img> elements as Picture objects, sets each picture's Placement to MoveAndSize so it stays anchored to its cell, and saves the result as an XLSX workbook.
class Program
{
    static void Main(string[] args)
    {
        // Expect two arguments: input HTML file path and output Excel file path
        if (args == null || args.Length < 2)
        {
            Console.WriteLine("Usage: Program <inputHtmlPath> <outputExcelPath>");
            return;
        }

        string htmlPath = args[0];
        string excelPath = args[1];

        // Verify input HTML file exists
        if (!File.Exists(htmlPath))
        {
            Console.WriteLine($"Error: HTML file not found at '{htmlPath}'.");
            return;
        }

        // Ensure output directory exists
        try
        {
            string outputDir = Path.GetDirectoryName(excelPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to prepare output directory: {ex.Message}");
            return;
        }

        try
        {
            // Load the HTML file. Aspose.Cells automatically extracts embedded images
            // and creates Picture objects in the resulting workbook.
            HtmlLoadOptions loadOptions = new HtmlLoadOptions();
            Workbook workbook = new Workbook(htmlPath, loadOptions);

            // Adjust picture anchoring so each picture moves and resizes with its cell.
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                foreach (Picture picture in sheet.Pictures)
                {
                    picture.Placement = PlacementType.MoveAndSize;
                    // Offsets are not required for basic anchoring; they are omitted for compatibility.
                }
            }

            // Save the workbook as an Excel file.
            workbook.Save(excelPath, SaveFormat.Xlsx);
            Console.WriteLine($"Conversion successful. Excel file saved to '{excelPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Conversion failed: {ex.Message}");
        }
    }
}
