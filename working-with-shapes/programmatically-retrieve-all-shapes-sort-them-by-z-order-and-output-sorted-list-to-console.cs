// Title: C# Example: Retrieve All Worksheet Shapes and Display Their Z‑Order Using Aspose.Cells
// Common Searches: C# code to list all shapes in an Excel worksheet with their Z-order using Aspose.Cells | how to get shape names and Z-index from a workbook with Aspose.Cells for .NET | enumerate worksheet shapes sorted by Z-order in Aspose.Cells C# | Aspose.Cells retrieve shape alternative text and auto shape type in Z-order sequence | display shape properties by Z-order for each sheet using Aspose.Cells .NET
// Tags: Aspose.Cells enumerate worksheet shapes | C# retrieve shape Z-order Aspose.Cells | list shape properties Excel Aspose.Cells | Aspose.Cells extract shape alternative text | C# iterate shapes collection by Z-index

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeZOrderSorter
{
    // The sample loads an Excel workbook with Aspose.Cells, walks through each worksheet, and if shapes exist, iterates the Shapes collection (already ordered by Z‑order). For every shape it prints the shape name, its sequential Z‑order index, the AutoShapeType when applicable, and any alternative text, while handling missing files and runtime exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the input workbook path.
            string workbookPath = (args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
                ? args[0]
                : "input.xlsx";

            // Prevent FileNotFoundException.
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: The file \"{workbookPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(workbookPath);
                Console.WriteLine($"Workbook \"{workbookPath}\" loaded successfully.");
                Console.WriteLine();

                // Iterate through each worksheet.
                foreach (Worksheet worksheet in workbook.Worksheets)
                {
                    try
                    {
                        if (worksheet.Shapes.Count == 0)
                        {
                            Console.WriteLine($"Worksheet \"{worksheet.Name}\" contains no shapes.");
                            continue;
                        }

                        Console.WriteLine($"Worksheet \"{worksheet.Name}\" – Shapes sorted by Z-order:");

                        // The Shapes collection is already ordered by Z-order.
                        int zOrder = 0;
                        foreach (Shape shape in worksheet.Shapes)
                        {
                            // Build shape information string.
                            string shapeInfo = $"Name: \"{shape.Name}\", ZOrder: {zOrder}";

                            // AutoShapeType may throw if the shape is not an auto shape.
                            try
                            {
                                shapeInfo += $", AutoShapeType: {shape.AutoShapeType}";
                            }
                            catch
                            {
                                // Ignore if not applicable.
                            }

                            if (!string.IsNullOrEmpty(shape.AlternativeText))
                            {
                                shapeInfo += $", AltText: \"{shape.AlternativeText}\"";
                            }

                            Console.WriteLine("  " + shapeInfo);
                            zOrder++;
                        }

                        Console.WriteLine();
                    }
                    catch (Exception wsEx)
                    {
                        Console.WriteLine($"Error processing worksheet \"{worksheet.Name}\": {wsEx.Message}");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
