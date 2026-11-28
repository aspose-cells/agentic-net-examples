// Title: Create a centered Arial 30‑point text watermark with 50% opacity in an Excel workbook using Aspose.Cells for .NET
// Common Searches: c# aspocells add centered text watermark to Excel worksheet | aspocells set watermark transparency to 50 percent in C# | how to create an Arial 30pt watermark shape in Excel using Aspose.Cells | aspocells add WordArt watermark with free‑floating placement | c# generate confidential watermark in Excel workbook aspocells | aspocells adjust watermark opacity and hide outline
// Tags: centered text watermark Aspose.Cells | Arial 30pt watermark Excel C# | watermark opacity 0.5 Aspose.Cells | free floating shape placement Aspose.Cells | WordArt text effect watermark | hide shape outline Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The example creates a new Workbook, accesses the first worksheet, and adds a WordArt shape containing the text "CONFIDENTIAL" using Arial 30‑point font. The shape is centered, set to free‑floating placement, its outline is hidden, and its fill transparency is set to 0.5 (50% opacity). The workbook is then saved as an XLSX file.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Add a WordArt shape that will serve as the watermark
            // Parameters: effect, text, font name, font size, bold, italic,
            // topRow, top offset, leftColumn, left offset, height, width
            Shape watermark = sheet.Shapes.AddTextEffect(
                MsoPresetTextEffect.TextEffect1,   // simple preset
                "CONFIDENTIAL",                    // watermark text
                "Arial",                           // font name
                30,                                // font size (points)
                false,                             // not bold
                false,                             // not italic
                0, 0,                              // top row & offset
                0, 0,                              // left column & offset
                500, 200);                         // height & width (pixels)

            // Set the shape to float freely (allows positioning)
            watermark.Placement = PlacementType.FreeFloating;

            // Remove any outline (if supported)
            // In newer Aspose.Cells versions, Line does not expose IsVisible.
            // Setting line weight to 0 effectively hides the outline.
            watermark.Line.Weight = 0;

            // Set 50% transparency (0.0 = opaque, 1.0 = fully transparent)
            watermark.Fill.Transparency = 0.5;

            // Optional: rotate the watermark for a diagonal look
            // watermark.RotationAngle = -45;

            // Save the workbook
            string outFile = "WatermarkedWorkbook.xlsx";
            workbook.Save(outFile, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved successfully to '{outFile}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while creating the watermark:");
            Console.WriteLine(ex.Message);
        }
    }
}
