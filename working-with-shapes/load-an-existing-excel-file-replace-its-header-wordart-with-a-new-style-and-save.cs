// Title: Replace an Excel worksheet header WordArt with a preset style using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells replace header WordArt with PresetWordArtStyle.WordArtStyle7 | How to change the style of a WordArt shape in an Excel file using Aspose.Cells | Iterate worksheet shapes to find WordArt and set font size with Aspose.Cells .NET | Apply a preset WordArt style to a header shape and save the workbook in C# | Load an existing .xlsx, modify WordArt text effects, and save using Aspose.Cells
// Tags: replace header WordArt Aspose.Cells C# | WordArt style preset Aspose.Cells | set WordArt font size Aspose.Cells | iterate worksheet shapes Aspose.Cells | save modified workbook Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Drawing.Texts;

namespace ReplaceHeaderWordArt
{
    // The example loads an existing .xlsx workbook, scans the first worksheet for a WordArt shape, applies the PresetWordArtStyle.WordArtStyle7 preset, changes the font size to 24 points, and saves the updated file as a new workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths.
            // Adjust these paths as needed for your environment.
            string inputFile = "HeaderWordArt.xlsx";
            string outputFile = "HeaderWordArt_Styled.xlsx";

            try
            {
                // Verify that the input file exists to avoid FileNotFoundException.
                if (!File.Exists(inputFile))
                {
                    Console.WriteLine($"Input file \"{inputFile}\" was not found.");
                    return;
                }

                // Load the existing workbook.
                Workbook workbook = new Workbook(inputFile);
                // Assume the header is on the first worksheet.
                Worksheet worksheet = workbook.Worksheets[0];

                bool wordArtFound = false;

                // Iterate through all shapes on the worksheet.
                foreach (Shape shape in worksheet.Shapes)
                {
                    // Check if the shape is a WordArt object.
                    if (shape.IsWordArt)
                    {
                        Console.WriteLine($"Found WordArt shape: \"{shape.Name}\"");

                        // Apply a new preset WordArt style.
                        shape.TextBody.SetWordArtStyle(PresetWordArtStyle.WordArtStyle7);
                        Console.WriteLine("Applied PresetWordArtStyle.WordArtStyle7.");

                        // Optionally adjust additional text effect properties.
                        shape.TextEffect.FontSize = 24; // size in points
                        Console.WriteLine("Set FontSize to 24 points.");

                        wordArtFound = true;
                        // Break after the first header WordArt is processed.
                        break;
                    }
                }

                if (!wordArtFound)
                {
                    Console.WriteLine("No WordArt shape was found in the worksheet.");
                }

                // Save the modified workbook.
                workbook.Save(outputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
