// Title: Apply the Bold Wave WordArt preset to shapes on Excel worksheets whose names start with "Report" using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# apply Bold Wave WordArt style to shapes on worksheets with name prefix Report | filter worksheets by name prefix and set WordArt style for shapes in Aspose.Cells | C# example to use SetWordArtStyle with PresetWordArtStyle.WordArtStyle2 on specific sheets | how to apply preset WordArt formatting to shapes only on certain Excel worksheets using Aspose.Cells | apply WordArt formatting to Excel shapes on worksheets that start with Report in .NET
// Tags: apply preset WordArt style Aspose.Cells | shape TextBody SetWordArtStyle C# | worksheet name prefix filtering Aspose.Cells | Bold Wave WordArtStyle2 Aspose.Cells | modify Excel shapes on specific worksheets .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Drawing.Texts;

namespace ApplyWordArtStyle
{
    // The sample loads an Excel workbook, selects worksheets whose names begin with "Report", iterates through each shape that contains a TextBody, applies the Bold Wave preset (PresetWordArtStyle.WordArtStyle2) via SetWordArtStyle, and saves the updated file.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook \"{inputPath}\" loaded successfully.");

                // Iterate through all worksheets
                foreach (Worksheet worksheet in workbook.Worksheets)
                {
                    // Process only worksheets whose names start with "Report"
                    if (worksheet.Name.StartsWith("Report", StringComparison.OrdinalIgnoreCase))
                    {
                        Console.WriteLine($"Processing worksheet \"{worksheet.Name}\".");

                        // Iterate through all shapes on the worksheet
                        foreach (Shape shape in worksheet.Shapes)
                        {
                            // Ensure the shape has a TextBody (required for WordArt styling)
                            if (shape.TextBody != null)
                            {
                                try
                                {
                                    // Apply the preset WordArt style "Bold Wave"
                                    // The closest preset in the enumeration is WordArtStyle2 (you may adjust if a different style is required)
                                    shape.TextBody.SetWordArtStyle(PresetWordArtStyle.WordArtStyle2);
                                    Console.WriteLine($"Applied Bold Wave style to shape ID {shape.Id} on worksheet \"{worksheet.Name}\".");
                                }
                                catch (Exception ex)
                                {
                                    Console.WriteLine($"Failed to apply style to shape ID {shape.Id} on worksheet \"{worksheet.Name}\": {ex.Message}");
                                }
                            }
                            else
                            {
                                Console.WriteLine($"Shape ID {shape.Id} on worksheet \"{worksheet.Name}\" does not support TextBody; skipped.");
                            }
                        }
                    }
                    else
                    {
                        Console.WriteLine($"Skipping worksheet \"{worksheet.Name}\" (does not start with \"Report\").");
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully as \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An unexpected error occurred: {ex.Message}");
            }
        }
    }
}
