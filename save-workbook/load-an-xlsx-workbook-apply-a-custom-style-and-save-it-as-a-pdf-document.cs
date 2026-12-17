// Title: Create a custom cell style in C# with Aspose.Cells, apply it to a range, and export the workbook to PDF/A‑1b
// Common Searches: how to define and apply a custom style to a range in Aspose.Cells C# before saving as PDF | Aspose.Cells C# export styled Excel worksheet to PDF with PDF/A-1b compliance | C# code to set bold dark blue font and light yellow background for cells A1:C3 using Aspose.Cells | set OnePagePerSheet false in PdfSaveOptions when converting Excel to PDF with Aspose.Cells | calculate formulas in an Aspose.Cells workbook before PDF conversion in C#
// Tags: custom cell style Aspose.Cells C# | apply style to range A1:C3 Aspose.Cells | PdfSaveOptions OnePagePerSheet false | PDF/A-1b compliance Aspose.Cells | calculate formulas before PDF export Aspose.Cells

using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Rendering;

// The example loads an XLSX workbook, creates a custom style (Arial 12 pt bold dark‑blue font, light‑yellow background, thin gray borders), applies it to the A1:C3 range, recalculates any formulas, and saves the workbook as a PDF using PdfSaveOptions with OnePagePerSheet disabled and PDF/A‑1b compliance.
class Program
{
    static void Main(string[] args)
    {
        // Define input and output file paths
        string inputPath = "input.xlsx";
        string outputPath = "output.pdf";

        // Verify that the input file exists
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the XLSX workbook
            Workbook workbook = new Workbook(inputPath);

            // Access the first worksheet (you can change the index or name as needed)
            Worksheet worksheet = workbook.Worksheets[0];

            // -------------------------------------------------
            // Create a custom style
            // -------------------------------------------------
            Style customStyle = workbook.CreateStyle();
            customStyle.Font.Name = "Arial";
            customStyle.Font.Size = 12;
            customStyle.Font.IsBold = true;
            customStyle.Font.Color = Color.DarkBlue;
            customStyle.ForegroundColor = Color.LightYellow;
            customStyle.Pattern = BackgroundType.Solid;
            customStyle.Borders[BorderType.BottomBorder].LineStyle = CellBorderType.Thin;
            customStyle.Borders[BorderType.BottomBorder].Color = Color.Gray;
            customStyle.Borders[BorderType.TopBorder].LineStyle = CellBorderType.Thin;
            customStyle.Borders[BorderType.TopBorder].Color = Color.Gray;
            customStyle.Borders[BorderType.LeftBorder].LineStyle = CellBorderType.Thin;
            customStyle.Borders[BorderType.LeftBorder].Color = Color.Gray;
            customStyle.Borders[BorderType.RightBorder].LineStyle = CellBorderType.Thin;
            customStyle.Borders[BorderType.RightBorder].Color = Color.Gray;

            // Define which parts of the style should be applied
            StyleFlag styleFlag = new StyleFlag { All = true };

            // Apply the style to a specific range (A1:C3 in this example)
            Aspose.Cells.Range targetRange = worksheet.Cells.CreateRange("A1", "C3");
            targetRange.ApplyStyle(customStyle, styleFlag);

            // Ensure any formulas are calculated before saving
            workbook.CalculateFormula();

            // -------------------------------------------------
            // Save the workbook as PDF with optional settings
            // -------------------------------------------------
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                OnePagePerSheet = false,
                Compliance = PdfCompliance.PdfA1b
                // Additional options like ImageQuality, OptimizeImage can be set here
            };

            workbook.Save(outputPath, pdfOptions);

            Console.WriteLine($"Success: Workbook has been saved as PDF to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Exception occurred: {ex.Message}");
            Console.WriteLine($"Stack Trace: {ex.StackTrace}");
        }
    }
}
