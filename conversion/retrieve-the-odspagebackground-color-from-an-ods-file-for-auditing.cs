// Title: How to extract the page background color from an ODS file using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells example to get ODS worksheet page background color | retrieve ODS page background type and color with Aspose.Cells .NET | audit ODS file page setup background using Aspose.Cells API | read ODS page background ARGB values in a .NET application | determine if ODS page background is a solid color or graphic with Aspose.Cells
// Tags: Aspose.Cells OdsPageBackground color extraction | C# ODS page background type detection | Aspose.Cells read ODS page setup background | extract ODS page background ARGB with Aspose | audit ODS workbook page background using .NET

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Ods;

namespace OdsPageBackgroundAudit
{
    // This C# console program loads an ODS workbook with Aspose.Cells, accesses the first worksheet's PageSetup, reads the OdsPageBackground object, prints its Type, and when the type is Color outputs the ARGB components and known color name; for graphic backgrounds it reports graphic type, position, link status and data size, while handling missing files and empty workbooks.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the ODS file path
            string odsPath;
            if (args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
            {
                odsPath = args[0];
            }
            else
            {
                odsPath = "input.ods"; // default file name in the working directory
            }

            // Validate file existence
            if (!File.Exists(odsPath))
            {
                Console.Error.WriteLine($"Error: The file \"{odsPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the ODS workbook (format is auto‑detected from the file extension)
                Workbook workbook = new Workbook(odsPath);

                // Ensure the workbook contains at least one worksheet
                if (workbook.Worksheets.Count == 0)
                {
                    Console.Error.WriteLine("Error: The workbook contains no worksheets.");
                    return;
                }

                Worksheet worksheet = workbook.Worksheets[0];

                // Access the page setup and ODS page background
                PageSetup pageSetup = worksheet.PageSetup;
                OdsPageBackground odsBackground = pageSetup.ODSPageBackground;

                // Output the background type
                Console.WriteLine($"Background Type: {odsBackground.Type}");

                // If the background type is Color, retrieve and display the color
                if (odsBackground.Type == OdsPageBackgroundType.Color)
                {
                    Color bgColor = odsBackground.Color;
                    Console.WriteLine("Background Color (ARGB):");
                    Console.WriteLine($"  A = {bgColor.A}");
                    Console.WriteLine($"  R = {bgColor.R}");
                    Console.WriteLine($"  G = {bgColor.G}");
                    Console.WriteLine($"  B = {bgColor.B}");
                    Console.WriteLine($"  Known Color Name: {(bgColor.IsKnownColor ? bgColor.Name : "N/A")}");
                }
                else
                {
                    Console.WriteLine("The page background is not set to a solid color.");

                    // Additional info for graphic backgrounds
                    if (odsBackground.Type == OdsPageBackgroundType.Graphic)
                    {
                        Console.WriteLine("Background is a graphic.");
                        Console.WriteLine($"  Graphic Type: {odsBackground.GraphicType}");
                        Console.WriteLine($"  Graphic Position: {odsBackground.GraphicPositionType}");
                        Console.WriteLine($"  Is Linked Graphic: {odsBackground.IsLink}");
                        Console.WriteLine($"  Linked Graphic Path: {odsBackground.LinkedGraphic ?? "N/A"}");
                        Console.WriteLine($"  Graphic Data Length: {(odsBackground.GraphicData?.Length ?? 0)} bytes");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An exception occurred while processing the ODS file: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
