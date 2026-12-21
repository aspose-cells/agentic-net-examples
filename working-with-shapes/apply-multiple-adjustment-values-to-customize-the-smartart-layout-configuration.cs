// Title: How to modify and add SmartArt adjustment guides and reposition the resulting group shape using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells change SmartArt adjustment guide values in an existing workbook | Add new ShapeGuide to a SmartArt shape with Aspose.Cells .NET | Retrieve SmartArt result as GroupShape and set its position using Aspose.Cells | Update multiple SmartArt geometry adjustment values programmatically with Aspose.Cells | Iterate SmartArt shapes in Excel and adjust their guides using Aspose.Cells for .NET
// Tags: modify SmartArt adjustment guides Aspose.Cells | create additional ShapeGuide for SmartArt Aspose.Cells | extract SmartArt GroupShape result Aspose.Cells | set GroupShape coordinates for SmartArt Aspose.Cells | SmartArt geometry guide manipulation Aspose.Cells .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace SmartArtAdjustDemo
{
    // The example loads an Excel workbook, finds SmartArt shapes on the first worksheet, accesses each shape's Geometry to read its ShapeAdjustValues collection, updates existing adjustment guides or adds new ones with specified values, optionally obtains the SmartArt's resulting GroupShape to reposition it, and saves the modified workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths.
            string inputPath = "SmartArtInput.xlsx";
            string outputPath = "SmartArtAdjusted.xlsx";

            // Verify that the input workbook exists.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: {inputPath}");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);
                Worksheet worksheet = workbook.Worksheets[0];
                ShapeCollection shapes = worksheet.Shapes;

                bool smartArtFound = false;

                // Iterate through all shapes to locate SmartArt shapes.
                foreach (Shape shape in shapes)
                {
                    // Check if the shape is a SmartArt object.
                    if (shape.IsSmartArt && shape is SmartArtShape smartArtShape)
                    {
                        smartArtFound = true;
                        Console.WriteLine($"SmartArt shape found. Name: {smartArtShape.Name}");

                        // Access the geometry of the SmartArt shape.
                        Geometry geometry = smartArtShape.Geometry;
                        if (geometry == null)
                        {
                            Console.WriteLine("Geometry object is null; cannot adjust values.");
                            continue;
                        }

                        // Retrieve the collection of adjustment guides.
                        ShapeGuideCollection adjustValues = geometry.ShapeAdjustValues;

                        // Desired adjustment values (example values).
                        double[] newValues = { 0.3, 0.6, 0.15 };
                        string[] guideNames = { "Adjust1", "Adjust2", "Adjust3" };

                        for (int i = 0; i < newValues.Length; i++)
                        {
                            if (i < adjustValues.Count)
                            {
                                // Modify existing guide.
                                ShapeGuide guide = adjustValues[i];
                                Console.WriteLine($"Modifying existing guide at index {i} from {guide.Value} to {newValues[i]}");
                                guide.Value = newValues[i];
                            }
                            else
                            {
                                // Add a new guide with a custom name.
                                string nameToAdd = guideNames[i];
                                Console.WriteLine($"Adding new guide '{nameToAdd}' with value {newValues[i]}");
                                adjustValues.Add(nameToAdd, newValues[i]);
                            }
                        }

                        // Optionally retrieve the result of the SmartArt as grouped shapes and reposition them.
                        try
                        {
                            GroupShape resultGroup = smartArtShape.GetResultOfSmartArt();
                            if (resultGroup != null)
                            {
                                resultGroup.Left = 100;
                                resultGroup.Top = 50;
                                Console.WriteLine("Repositioned the resulting grouped SmartArt.");
                            }
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"Unable to get result of SmartArt: {ex.Message}");
                        }
                    }
                }

                if (!smartArtFound)
                {
                    Console.WriteLine("No SmartArt shapes were found in the workbook.");
                }

                // Save the modified workbook.
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine($"Stack Trace: {ex.StackTrace}");
            }
        }
    }
}
