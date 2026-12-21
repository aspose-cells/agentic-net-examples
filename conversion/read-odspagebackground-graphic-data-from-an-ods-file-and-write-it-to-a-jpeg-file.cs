// Title: How to extract the page background image from an ODS worksheet and save it as a JPEG using Aspose.Cells in C#
// Common Searches: C# code to read ODS worksheet page background and export it as JPEG with Aspose.Cells | Aspose.Cells extract embedded ODS page background graphic to image file | How to handle linked background graphics in ODS files using Aspose.Cells .NET | Programmatically save ODS page background as a JPEG in C# | Retrieve ODS page background image bytes with Aspose.Cells
// Tags: Aspose.Cells OdsPageBackground extraction C# | export ODS page background to JPEG .NET | read embedded ODS graphic data Aspose | handle linked ODS background image Aspose.Cells | write ODS background bytes to image file C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Ods;

namespace OdsPageBackgroundExtractor
{
    // The example loads an ODS workbook with Aspose.Cells, accesses the first worksheet's OdsPageBackground via PageSetup, detects whether the background is a linked graphic or embedded data, and then either copies the linked file or writes the raw graphic bytes to a JPEG file, providing error handling for missing files and exceptions.
    class Program
    {
        /// <param name="args">
        /// args[0] - Path to the source ODS file.<br/>
        /// args[1] - Path where the JPEG image will be saved.
        /// </param>
        static void Main(string[] args)
        {
            if (args == null || args.Length < 2)
            {
                Console.WriteLine("Usage: OdsPageBackgroundExtractor <input.ods> <output.jpg>");
                return;
            }

            string odsPath = args[0];
            string jpegPath = args[1];

            if (!File.Exists(odsPath))
            {
                Console.WriteLine($"Error: Input file not found: {odsPath}");
                return;
            }

            try
            {
                // Load the ODS workbook
                Workbook workbook = new Workbook(odsPath);

                // Work with the first worksheet (ODS page background is per worksheet)
                Worksheet sheet = workbook.Worksheets[0];
                PageSetup pageSetup = sheet.PageSetup;

                // Access the ODS page background object
                OdsPageBackground background = pageSetup.ODSPageBackground;

                if (background == null)
                {
                    Console.WriteLine("No ODS page background information found.");
                    return;
                }

                // Handle linked graphic background
                if (background.IsLink)
                {
                    string linkedPath = background.LinkedGraphic;
                    if (string.IsNullOrEmpty(linkedPath))
                    {
                        Console.WriteLine("Background is a linked graphic but the link path is empty.");
                        return;
                    }

                    // Resolve relative path based on the ODS file location
                    string odsDirectory = Path.GetDirectoryName(Path.GetFullPath(odsPath));
                    if (odsDirectory == null)
                    {
                        Console.WriteLine("Unable to determine ODS file directory.");
                        return;
                    }

                    string resolvedPath = Path.Combine(odsDirectory, linkedPath);
                    if (!File.Exists(resolvedPath))
                    {
                        Console.WriteLine($"Linked graphic file not found: {resolvedPath}");
                        return;
                    }

                    // Copy the linked file to the target path (renaming to .jpg if necessary)
                    File.Copy(resolvedPath, jpegPath, true);
                    Console.WriteLine($"Linked graphic extracted to: {jpegPath}");
                    return;
                }

                // Handle embedded graphic data
                byte[] graphicBytes = background.GraphicData;
                if (graphicBytes == null || graphicBytes.Length == 0)
                {
                    Console.WriteLine("No graphic data found in the ODS page background.");
                    return;
                }

                // Write the raw graphic bytes to the output file.
                // If the original data is not JPEG, the file will retain its original format.
                File.WriteAllBytes(jpegPath, graphicBytes);
                Console.WriteLine($"Graphic background extracted to: {jpegPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the ODS file: {ex.Message}");
            }
        }
    }
}
