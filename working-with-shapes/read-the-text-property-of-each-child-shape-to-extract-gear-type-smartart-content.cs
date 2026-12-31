using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace SmartArtGearExtractor
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Expects a single argument: the path to an existing Excel file that contains SmartArt.
        /// The program extracts the text of each child shape inside SmartArt objects (Gear type or any type)
        /// and prints it to the console.
        /// </summary>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length != 1)
            {
                Console.WriteLine("Usage: SmartArtGearExtractor <input.xlsx>");
                return;
            }

            string inputPath = args[0];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: File not found - {inputPath}");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Console.WriteLine($"Processing worksheet: {sheet.Name}");

                    ShapeCollection shapes = sheet.Shapes;
                    int shapeCounter = 0;

                    // Iterate through each shape in the worksheet
                    foreach (Shape shape in shapes)
                    {
                        shapeCounter++;

                        // Identify SmartArt shapes
                        if (!shape.IsSmartArt)
                            continue;

                        Console.WriteLine($"Found SmartArt shape (Shape #{shapeCounter})");

                        // Cast to SmartArtShape to access SmartArt specific methods
                        if (shape is not SmartArtShape smartArt)
                        {
                            Console.WriteLine("  Unable to cast to SmartArtShape – skipping.");
                            continue;
                        }

                        try
                        {
                            // Convert SmartArt to a GroupShape which contains the individual child shapes
                            GroupShape group = smartArt.GetResultOfSmartArt();
                            if (group == null)
                            {
                                Console.WriteLine("  GetResultOfSmartArt returned null – cannot extract children.");
                                continue;
                            }

                            // Retrieve the child shapes that belong to the group
                            Shape[] childShapes = group.GetGroupedShapes();
                            Console.WriteLine($"  SmartArt contains {childShapes.Length} child shape(s).");

                            // Iterate through child shapes and output their textual content
                            for (int i = 0; i < childShapes.Length; i++)
                            {
                                Shape child = childShapes[i];
                                string displayedText = child.AlternativeText ?? string.Empty;

                                // Attempt to read Text property via reflection for shapes that expose it.
                                var textProp = child.GetType().GetProperty("Text");
                                if (textProp != null && textProp.CanRead)
                                {
                                    try
                                    {
                                        object value = textProp.GetValue(child);
                                        if (value != null)
                                            displayedText = value.ToString();
                                    }
                                    catch
                                    {
                                        // Ignore reflection errors – fall back to AlternativeText.
                                    }
                                }

                                Console.WriteLine($"    Child #{i + 1}: Type={child.Type}, Text=\"{displayedText}\"");
                            }
                        }
                        catch (Exception exShape)
                        {
                            Console.WriteLine($"  Error processing SmartArt shape: {exShape.Message}");
                        }
                    }
                }

                Console.WriteLine("Processing completed.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An unexpected error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}