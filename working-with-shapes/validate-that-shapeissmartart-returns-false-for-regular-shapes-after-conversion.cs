using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeSmartArtValidation
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 2. Add a regular auto shape (Rectangle) to the worksheet.
                //    This shape is NOT a SmartArt object.
                // -----------------------------------------------------------------
                // Parameters: AutoShapeType, upper left row, upper left column,
                //             top offset (pixels), left offset (pixels),
                //             width (pixels), height (pixels)
                Shape regularShape = worksheet.Shapes.AddAutoShape(
                    AutoShapeType.Rectangle, 2, 2, 0, 0, 150, 80);

                // Give the shape a name for easier debugging.
                regularShape.Name = "RegularRectangle";

                // -----------------------------------------------------------------
                // 3. Verify that IsSmartArt returns false for the regular shape.
                // -----------------------------------------------------------------
                bool isSmartArt = regularShape.IsSmartArt;
                Console.WriteLine($"Shape \"{regularShape.Name}\" IsSmartArt = {isSmartArt}");

                if (!isSmartArt)
                {
                    Console.WriteLine("PASS: Regular shape correctly reports IsSmartArt = false.");
                }
                else
                {
                    Console.WriteLine("FAIL: Regular shape incorrectly reports IsSmartArt = true.");
                }

                // -----------------------------------------------------------------
                // 4. (Optional) Demonstrate conversion of a SmartArt shape to a group
                //    and verify that the resulting shapes are also not SmartArt.
                // -----------------------------------------------------------------
                string smartArtFile = "SmartArtSample.xlsx";

                if (File.Exists(smartArtFile))
                {
                    try
                    {
                        Workbook smartArtWb = new Workbook(smartArtFile);
                        Worksheet smartArtWs = smartArtWb.Worksheets[0];

                        // Find the first SmartArtShape in the worksheet.
                        SmartArtShape smartArtShape = null;
                        foreach (Shape shp in smartArtWs.Shapes)
                        {
                            if (shp is SmartArtShape sa)
                            {
                                smartArtShape = sa;
                                break;
                            }
                        }

                        if (smartArtShape != null)
                        {
                            Console.WriteLine($"Found SmartArt shape \"{smartArtShape.Name}\". Converting to group...");

                            // Convert SmartArt to a grouped shape.
                            GroupShape group = smartArtShape.GetResultOfSmartArt();

                            // After conversion, each shape inside the group should not be SmartArt.
                            Shape[] innerShapes = group.GetGroupedShapes();
                            foreach (Shape innerShape in innerShapes)
                            {
                                Console.WriteLine($"Inner shape \"{innerShape.Name}\" IsSmartArt = {innerShape.IsSmartArt}");
                                if (!innerShape.IsSmartArt)
                                {
                                    Console.WriteLine("PASS: Converted inner shape correctly reports IsSmartArt = false.");
                                }
                                else
                                {
                                    Console.WriteLine("FAIL: Converted inner shape incorrectly reports IsSmartArt = true.");
                                }
                            }
                        }
                        else
                        {
                            Console.WriteLine("No SmartArt shape found in the sample file.");
                        }
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Error processing SmartArt file: {ex.Message}");
                    }
                }
                else
                {
                    Console.WriteLine($"Optional SmartArt sample file \"{smartArtFile}\" not found. Skipping SmartArt conversion test.");
                }

                // -----------------------------------------------------------------
                // 5. Save the workbook (optional, just to demonstrate that the file is valid).
                // -----------------------------------------------------------------
                string outputPath = "ShapeSmartArtValidationResult.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}