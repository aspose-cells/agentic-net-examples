// Title: Merge cells D5‑F5, apply a currency number format, and save the workbook as PDF with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells merge D5:F5 and set currency format before exporting to PDF | How to apply built‑in currency style to a merged range in Aspose.Cells and save as PDF | Export an Excel workbook to PDF after merging cells and formatting numbers using Aspose.Cells for .NET | Aspose.Cells example for merging cells, applying number format, and converting to PDF in C# | Save workbook as PDF after formatting merged cells with currency style in Aspose.Cells
// Tags: merge cells D5:F5 Aspose.Cells | currency number format style Aspose.Cells | export workbook to PDF Aspose.Cells | apply style flag all Aspose.Cells | create range D5:F5 Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

// The C# program loads 'input.xlsx', merges the range D5‑F5 on the first worksheet, applies the built‑in currency number format (style 164) to the merged cells, and saves the workbook as 'output.pdf' using Aspose.Cells.
class Program
{
    static void Main(string[] args)
    {
        // Define input and output file paths
        string inputPath = "input.xlsx";
        string outputPath = "output.pdf";

        // Verify that the input file exists to avoid FileNotFoundException
        if (!File.Exists(inputPath))
        {
            Console.Error.WriteLine($"Input file not found: '{inputPath}'.");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);
            Worksheet worksheet = workbook.Worksheets[0]; // work with the first worksheet

            // Merge cells D5:F5 (zero‑based indexes: row 4, columns 3 to 5)
            worksheet.Cells.Merge(4, 3, 4, 5);

            // Apply currency number format to the merged range
            Style style = worksheet.Cells["D5"].GetStyle();
            style.Number = 164; // built‑in currency format

            // Apply the style to the merged range (apply all style attributes)
            worksheet.Cells.CreateRange("D5:F5")
                     .ApplyStyle(style, new StyleFlag { All = true });

            // Save the workbook as PDF
            workbook.Save(outputPath, SaveFormat.Pdf);

            Console.WriteLine($"Workbook processed successfully. PDF saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}
