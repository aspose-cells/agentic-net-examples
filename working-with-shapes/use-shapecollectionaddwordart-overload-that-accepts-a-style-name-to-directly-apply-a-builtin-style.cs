// Title: Insert WordArt with a preset style using ShapeCollection.AddWordArt in Aspose.Cells for .NET
// Common Searches: how to insert WordArt with a specific PresetWordArtStyle in Aspose.Cells C# | Aspose.Cells ShapeCollection AddWordArt overload example applying a built‑in style | C# code to add a WordArt shape using the PresetWordArtStyle enum on a worksheet | apply gradient WordArt style to an Excel file with Aspose.Cells .NET | using AddWordArt method to create styled WordArt in an Aspose.Cells workbook
// Tags: using ShapeCollection.AddWordArt for styled WordArt | built‑in WordArt style application Aspose.Cells | C# Aspose.Cells create WordArt shape | preset WordArt enumeration usage .NET | insert WordArt into Excel worksheet Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The example creates a new workbook, accesses the first worksheet, and uses ShapeCollection.AddWordArt with a PresetWordArtStyle enum value to add a WordArt shape. It verifies the shape type, then saves the workbook as WordArtStyleDemo.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Get the shape collection for the worksheet
            ShapeCollection shapes = worksheet.Shapes;

            // Choose a built‑in WordArt style (any value from PresetWordArtStyle enum)
            PresetWordArtStyle style = PresetWordArtStyle.WordArtStyle7; // Gradient Fill – Blue, Accent 1, Reflection

            // Add WordArt using the overload that accepts a style name.
            // Parameters: style, text, topRow, top (pixel offset), leftColumn, left (pixel offset), height (pixels), width (pixels)
            Shape wordArt = shapes.AddWordArt(
                style,
                "Aspose.Cells WordArt",
                topRow: 2,          // Upper‑left row index
                top: 10,            // Vertical offset in pixels
                leftColumn: 2,      // Upper‑left column index
                left: 10,           // Horizontal offset in pixels
                height: 100,        // Height in pixels
                width: 300);        // Width in pixels

            // Verify that the created shape is recognized as WordArt
            Console.WriteLine("IsWordArt: " + wordArt.IsWordArt);

            // Save the workbook to disk
            string outputPath = "WordArtStyleDemo.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            // Report any errors without hiding them
            Console.Error.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
