// Title: Replace SmartArt shape text in an Excel workbook using a dictionary of AlternativeText identifiers with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# replace SmartArt shape text using AlternativeText dictionary | Update SmartArt sub‑shapes text in Excel programmatically with Aspose.Cells | C# code to map SmartArt node identifiers to new text in an XLSX file | Convert SmartArt to GroupShape and change inner shape text with Aspose.Cells | Batch replace SmartArt node text based on AlternativeText property in .NET
// Tags: SmartArt group conversion for shape editing Aspose.Cells | dictionary based SmartArt text mapping C# | replace inner shape text using AlternativeText .NET | bulk edit Excel SmartArt elements Aspose.Cells | Aspose.Cells shape text replacement XLSX | grouped shapes text editing C#

using System;
using System.Collections.Generic;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace SmartArtTextReplacer
{
    // The program loads an Excel file, iterates through each worksheet to locate SmartArt shapes, converts each SmartArt shape to a GroupShape, and then replaces the text of inner shapes whose AlternativeText matches keys in a case‑insensitive dictionary, finally saving the modified workbook to the specified output path.
    class Program
    {
        /// <param name="args">
        /// args[0] – input Excel file path (required)
        /// args[1] – output Excel file path (optional, defaults to "output.xlsx")
        /// </param>
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // Validate arguments
            // -----------------------------------------------------------------
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: SmartArtTextReplacer <input.xlsx> [output.xlsx]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

            if (!System.IO.File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            // -----------------------------------------------------------------
            // Define the replacement dictionary.
            // Key   : the identifier of the SmartArt sub‑shape (we use AlternativeText)
            // Value : the new text that should appear in that sub‑shape.
            // -----------------------------------------------------------------
            var replacements = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                { "Title", "Quarterly Sales Overview" },
                { "Node1", "North America" },
                { "Node2", "Europe" },
                { "Node3", "Asia‑Pacific" }
                // Add more mappings as required.
            };

            try
            {
                // -----------------------------------------------------------------
                // Load the workbook.
                // -----------------------------------------------------------------
                var workbook = new Workbook(inputPath);

                // -----------------------------------------------------------------
                // Process each worksheet.
                // -----------------------------------------------------------------
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    ShapeCollection shapes = sheet.Shapes;

                    // Collect SmartArt shapes first because we will replace them with groups.
                    var smartArtShapes = new List<SmartArtShape>();

                    foreach (Shape shape in shapes)
                    {
                        if (shape.IsSmartArt && shape is SmartArtShape smartArt)
                        {
                            smartArtShapes.Add(smartArt);
                        }
                    }

                    // -----------------------------------------------------------------
                    // Replace text inside each SmartArt shape.
                    // -----------------------------------------------------------------
                    foreach (SmartArtShape smartArt in smartArtShapes)
                    {
                        // Convert the SmartArt to a GroupShape.
                        GroupShape group = smartArt.GetResultOfSmartArt();

                        if (group == null)
                        {
                            Console.WriteLine("Warning: Unable to convert SmartArt to GroupShape.");
                            continue;
                        }

                        // The original SmartArt shape remains in the collection.
                        // Optionally you can remove it:
                        // shapes.Remove(smartArt);

                        // Retrieve all shapes that belong to the group.
                        Shape[] innerShapes = group.GetGroupedShapes();

                        foreach (Shape inner in innerShapes)
                        {
                            // Use AlternativeText as the identifier; you may also use inner.Name if preferred.
                            string identifier = inner.AlternativeText?.Trim();

                            if (string.IsNullOrEmpty(identifier))
                                continue;

                            if (replacements.TryGetValue(identifier, out string newText))
                            {
                                // Most AutoShape derived objects expose a Text property.
                                // Not all shape types have Text; guard with try/catch.
                                try
                                {
                                    inner.Text = newText;
                                    Console.WriteLine($"Replaced text of shape \"{identifier}\" with \"{newText}\".");
                                }
                                catch (Exception ex)
                                {
                                    Console.WriteLine($"Failed to set text for shape \"{identifier}\": {ex.Message}");
                                }
                            }
                        }
                    }
                }

                // -----------------------------------------------------------------
                // Save the modified workbook.
                // -----------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
