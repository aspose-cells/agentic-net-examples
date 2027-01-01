// Title: Convert an Excel workbook to HTML with full cell formatting (fonts, colors, gridlines) using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells export .xlsx to HTML preserving cell font styles and colors | How to keep grid lines when converting Excel to HTML with Aspose.Cells | Aspose.Cells HtmlSaveOptions embed images as Base64 in HTML output | Export hidden worksheets to a single HTML file using Aspose.Cells in .NET | Save Excel workbook as HTML with formulas displayed as text using Aspose.Cells
// Tags: HtmlSaveOptions full cell style preservation | Excel to HTML conversion with grid line rendering | Base64 image embedding in Aspose.Cells HTML output | Include hidden worksheets in HTML export | Export formulas as displayed values in HTML

using System;
using System.IO;
using Aspose.Cells;

// The sample loads an Excel workbook with Aspose.Cells, configures HtmlSaveOptions to export the entire workbook to a single HTML file while preserving fonts, colors, grid lines, formulas, hidden worksheets, and embedding images as Base64, then saves the output and handles command‑line paths and file validation.
class Program
{
    static void Main(string[] args)
    {
        // Determine input and output paths. Command‑line arguments override defaults.
        string inputPath = "input.xlsx";
        string outputPath = "output.html";

        if (args.Length >= 1 && !string.IsNullOrWhiteSpace(args[0]))
            inputPath = args[0];

        if (args.Length >= 2 && !string.IsNullOrWhiteSpace(args[1]))
            outputPath = args[1];

        // Validate the input file.
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook.
            Workbook workbook = new Workbook(inputPath);

            // Configure HTML export options.
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions
            {
                // Export the whole workbook.
                ExportActiveWorksheetOnly = false,

                // Preserve grid lines.
                ExportGridLines = true,

                // Export formulas as they appear.
                ExportFormula = true,

                // Include hidden worksheets.
                ExportHiddenWorksheet = true,

                // Embed images as Base64.
                ExportImagesAsBase64 = true,

                // Keep all CSS in a single file.
                ExportWorksheetCSSSeparately = false
            };

            // Perform the conversion.
            workbook.Save(outputPath, htmlOptions);

            Console.WriteLine($"Successfully exported \"{inputPath}\" to HTML at \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            // Handle unexpected errors.
            Console.WriteLine("An error occurred during the export process:");
            Console.WriteLine(ex.Message);
        }
    }
}
