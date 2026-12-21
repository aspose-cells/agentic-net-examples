// Title: C# example: verify SmartArt conversion to GroupShape is not null using Aspose.Cells
// Common Searches: how to check if GetResultOfSmartArt returns a GroupShape in Aspose.Cells C# | Aspose.Cells C# validate SmartArt to GroupShape conversion before moving shape | C# code to ensure SmartArt conversion does not return null with Aspose.Cells | detect null GroupShape after converting SmartArt in Aspose.Cells workbook | iterate worksheets and validate SmartArt conversion using Aspose.Cells .NET
// Tags: Aspose.Cells SmartArt to GroupShape API | GetResultOfSmartArt null check C# | C# adjust GroupShape position | Iterate worksheet shapes Aspose.Cells | IsSmartArt shape detection C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace SmartArtConversionValidator
{
    // The sample loads an Excel workbook, iterates each worksheet's shape collection, identifies SmartArt shapes via IsSmartArt, casts them to SmartArtShape, converts them to GroupShape with GetResultOfSmartArt, verifies the result is not null, repositions the GroupShape, and saves the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths
            const string inputFile = "SmartArtInput.xlsx";
            const string outputFile = "SmartArtOutput.xlsx";

            // Verify that the input file exists
            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Error: Input file \"{inputFile}\" was not found.");
                return;
            }

            try
            {
                // Load the workbook containing SmartArt shapes
                Workbook workbook = new Workbook(inputFile);
                Console.WriteLine($"Loaded workbook \"{inputFile}\" successfully.");

                // Iterate through all worksheets
                foreach (Worksheet worksheet in workbook.Worksheets)
                {
                    ShapeCollection shapes = worksheet.Shapes;
                    Console.WriteLine($"Processing worksheet \"{worksheet.Name}\" with {shapes.Count} shape(s).");

                    // Examine each shape in the collection
                    for (int i = 0; i < shapes.Count; i++)
                    {
                        Shape shape = shapes[i];

                        // Check if the shape is a SmartArt object
                        if (shape.IsSmartArt)
                        {
                            // Attempt to cast to SmartArtShape
                            SmartArtShape smartArt = shape as SmartArtShape;
                            if (smartArt == null)
                            {
                                Console.WriteLine($"Warning: Shape at index {i} reports IsSmartArt but cannot be cast to SmartArtShape.");
                                continue;
                            }

                            // Convert SmartArt to a grouped shape
                            GroupShape groupShape = smartArt.GetResultOfSmartArt();

                            // Validate that the conversion returned a non‑null GroupShape
                            if (groupShape == null)
                            {
                                Console.WriteLine($"Error: SmartArt shape \"{smartArt.AlternativeText}\" (index {i}) conversion returned null.");
                                continue;
                            }

                            // Example operation on the resulting GroupShape (move it slightly)
                            groupShape.Left += 30;
                            groupShape.Top += 30;

                            Console.WriteLine($"Success: SmartArt \"{smartArt.AlternativeText}\" converted to GroupShape and repositioned.");
                        }
                    }
                }

                // Save the modified workbook
                workbook.Save(outputFile);
                Console.WriteLine($"Workbook saved as \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Exception encountered: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
