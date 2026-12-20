// Title: How to retrieve and log a shape's text shadow preset using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# get current PresetShadowType of a shape | log shape text shadow preset value in Aspose.Cells workbook | debugging shadow effect preset for worksheet shapes in .NET | retrieve shadow preset after applying to rectangle shape Aspose.Cells | C# code to read shape.ShadowEffect.PresetType in Aspose.Cells
// Tags: Aspose.Cells shape shadow preset retrieval | C# shape ShadowEffect.PresetType usage | Aspose.Cells worksheet shape text shadow debugging | retrieve PresetShadowType property Aspose.Cells | Aspose.Cells rectangle shape shadow effect

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Drawing.Texts;

namespace ShadowPresetDemo
{
    // The example creates a workbook, adds a rectangle shape, sets its ShadowEffect.PresetType, reads the current PresetShadowType, writes the value to the console for debugging, optionally changes the preset to show dynamic retrieval, and saves the workbook as an .xlsx file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Add a rectangle shape to the worksheet
                // Parameters: upper left row, upper left column, lower right row, lower right column, width (pixels), height (pixels)
                Shape shape = worksheet.Shapes.AddRectangle(2, 0, 2, 0, 150, 100);

                // Apply a shadow preset to the shape (this affects the shape itself, which includes its text)
                shape.ShadowEffect.PresetType = PresetShadowType.OffsetDiagonalBottomRight;

                // Retrieve the current shadow preset
                PresetShadowType currentPreset = shape.ShadowEffect.PresetType;

                // Log the retrieved preset for debugging
                Console.WriteLine("Current shadow preset of the shape's text: " + currentPreset);

                // Optionally, change the preset to demonstrate that retrieval works for different values
                shape.ShadowEffect.PresetType = PresetShadowType.OffsetTop;
                Console.WriteLine("Shadow preset changed to: " + shape.ShadowEffect.PresetType);

                // Save the workbook to verify the visual result (optional)
                string outputPath = "ShadowPresetDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine("Workbook saved to: " + outputPath);
            }
            catch (Exception ex)
            {
                // Log any unexpected errors
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
