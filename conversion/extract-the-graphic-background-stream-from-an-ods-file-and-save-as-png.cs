// Title: Extract embedded graphic background from an ODS worksheet and save it as PNG using Aspose.Cells for .NET
// Common Searches: how to extract an ODS worksheet background image to PNG with Aspose.Cells .NET | C# retrieve embedded ODS page background graphic using Aspose.Cells | save ODS page background as a PNG file in a .NET application | Aspose.Cells example for extracting ODS background stream and writing to PNG | extract graphic background from first worksheet of ODS using Aspose.Cells
// Tags: ODSPageBackground extraction Aspose.Cells | embedded ODS graphic to PNG C# | Aspose.Cells ODS background image handling | write ODS background stream to file .NET | convert ODS page background to PNG using Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Ods;

namespace ExtractOdsGraphicBackground
{
    // The sample validates command‑line arguments, loads an ODS workbook with Aspose.Cells, accesses the first worksheet's ODSPageBackground, confirms the background is an embedded graphic, reads the PNG byte array, and writes it directly to the specified output file.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: ExtractOdsGraphicBackground <input.ods> <output.png>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file not found: {inputPath}");
                return;
            }

            try
            {
                // Load the ODS workbook
                Workbook workbook = new Workbook(inputPath);

                // Assume we want the background from the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Access the ODS page background object
                OdsPageBackground odsBackground = worksheet.PageSetup.ODSPageBackground;

                // Check if the background is of graphic type and contains embedded data
                if (odsBackground.Type != OdsPageBackgroundType.Graphic)
                {
                    Console.WriteLine("The worksheet does not contain a graphic background.");
                    return;
                }

                // If the graphic is linked, we need to resolve the external file.
                // For this example we only handle embedded graphic data.
                if (odsBackground.IsLink)
                {
                    Console.WriteLine("The background graphic is linked. Linked graphics are not extracted in this demo.");
                    Console.WriteLine($"Linked graphic path: {odsBackground.LinkedGraphic}");
                    return;
                }

                byte[] graphicData = odsBackground.GraphicData;

                if (graphicData == null || graphicData.Length == 0)
                {
                    Console.WriteLine("No graphic data found in the ODS background.");
                    return;
                }

                // Write the graphic data directly to a PNG file.
                // The data stored in ODS is already in PNG format when GraphicType is set to Area or Tile.
                File.WriteAllBytes(outputPath, graphicData);
                Console.WriteLine($"Graphic background extracted successfully to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the ODS file: {ex.Message}");
            }
        }
    }
}
