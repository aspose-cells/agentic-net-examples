// Title: Extract the graphic background from an ODS worksheet and save it as a PNG using Aspose.Cells for .NET
// Common Searches: how to extract a worksheet background image from an ODS file with Aspose.Cells .NET | C# code to retrieve ODS page graphic background and write to PNG | Aspose.Cells OdsPageBackground graphic data extraction example | save ODS worksheet background as PNG using Aspose.Cells library | extract raw graphic stream from ODS workbook in C#
// Tags: extract ODS page background Aspose.Cells | save ODS graphic background as PNG C# | OdsPageBackground graphic data retrieval | Aspose.Cells ODS background image extraction | write ODS background byte array to file | C# ODS worksheet background extraction

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Ods;

namespace ExtractOdsGraphicBackground
{
    // The example loads an ODS workbook with Aspose.Cells, accesses the first worksheet's OdsPageBackground, confirms it is a graphic type, extracts the raw image bytes, and writes them directly to a PNG file specified by the user.
    class Program
    {
        /// <param name="args">
        /// args[0] - path to the source ODS file (required)
        /// args[1] - path for the output PNG file (optional, defaults to "background.png" in the same folder as the source)
        /// </param>
        static void Main(string[] args)
        {
            try
            {
                // Validate input arguments
                if (args == null || args.Length == 0 || string.IsNullOrWhiteSpace(args[0]))
                {
                    Console.WriteLine("Usage: ExtractOdsGraphicBackground <source.ods> [output.png]");
                    return;
                }

                string odsPath = args[0];
                if (!File.Exists(odsPath))
                {
                    Console.WriteLine($"Error: The file \"{odsPath}\" does not exist.");
                    return;
                }

                // Determine output path
                string outputPath;
                if (args.Length > 1 && !string.IsNullOrWhiteSpace(args[1]))
                {
                    outputPath = args[1];
                }
                else
                {
                    outputPath = Path.Combine(Path.GetDirectoryName(odsPath) ?? Environment.CurrentDirectory,
                                              "background.png");
                }

                // Load the ODS workbook
                Workbook workbook = new Workbook(odsPath);
                if (workbook.Worksheets.Count == 0)
                {
                    Console.WriteLine("Error: The ODS file contains no worksheets.");
                    return;
                }

                // Access the first worksheet (ODS background is per‑worksheet)
                Worksheet sheet = workbook.Worksheets[0];

                // Retrieve the ODS page background object
                OdsPageBackground odsBackground = sheet.PageSetup.ODSPageBackground;

                // Verify that the background type is graphic
                if (odsBackground.Type != OdsPageBackgroundType.Graphic)
                {
                    Console.WriteLine("The worksheet does not contain a graphic background.");
                    return;
                }

                // Obtain the raw graphic data (byte array)
                byte[] graphicData = odsBackground.GraphicData;
                if (graphicData == null || graphicData.Length == 0)
                {
                    Console.WriteLine("Graphic background data is empty.");
                    return;
                }

                // Write the graphic data directly to a PNG file.
                // ODS stores the image in its original format (commonly PNG). We assume PNG here.
                File.WriteAllBytes(outputPath, graphicData);
                Console.WriteLine($"Graphic background extracted successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An unexpected error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
