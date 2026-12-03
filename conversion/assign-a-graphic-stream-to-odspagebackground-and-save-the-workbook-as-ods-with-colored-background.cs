// Title: How to assign a PNG image stream to ODS page background and save a workbook with a colored background using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set ODS page background from image file stream | assign graphic data to ODSPageBackground and save as ODS in .NET | C# example for adding a colored background with image to ODS using Aspose.Cells | how to use OdsPageBackground graphic type Area in Aspose.Cells | save workbook with PNG background and solid color in ODS format using Aspose.Cells
// Tags: ODS page background graphic assignment Aspose.Cells | set ODSPageBackground image data C# | save workbook as ODS with background color Aspose.Cells | Aspose.Cells ODSPageBackground graphic type Area | C# ODS page setup background image

using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Ods;

namespace OdsPageBackgroundDemo
{
    // The sample loads a PNG file into a byte array, configures the first worksheet's ODSPageBackground to use a graphic of type Area, centers the image, applies a LightYellow solid background color, and saves the workbook as an ODS file using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the image that will be used as the page background.
            // Replace this with a valid image file path on your machine.
            string imagePath = "background.png";

            // Verify that the image file exists.
            if (!File.Exists(imagePath))
            {
                Console.WriteLine($"Error: Image file not found at '{imagePath}'.");
                return;
            }

            try
            {
                // Create a new workbook.
                Workbook workbook = new Workbook();

                // Access the first worksheet.
                Worksheet worksheet = workbook.Worksheets[0];

                // Access the PageSetup object of the worksheet.
                PageSetup pageSetup = worksheet.PageSetup;

                // Obtain the ODS page background object.
                OdsPageBackground odsBackground = pageSetup.ODSPageBackground;

                // Set the background type to Graphic so that a graphic can be applied.
                odsBackground.Type = OdsPageBackgroundType.Graphic;

                // Load the image file into a byte array and assign it to GraphicData.
                odsBackground.GraphicData = File.ReadAllBytes(imagePath);

                // Choose how the graphic will be rendered on the page.
                // Options include Area, Tile, Position, etc. Here we use Area.
                odsBackground.GraphicType = OdsPageBackgroundGraphicType.Area;

                // Optionally set the position of the graphic.
                odsBackground.GraphicPositionType = OdsPageBackgroundGraphicPositionType.CenterCenter;

                // Additionally, set a solid background color that will appear behind the graphic.
                odsBackground.Color = Color.LightYellow;

                // Save the workbook as an ODS file.
                string outputPath = "WorkbookWithGraphicBackground.ods";
                workbook.Save(outputPath, SaveFormat.Ods);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the ODS file:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
