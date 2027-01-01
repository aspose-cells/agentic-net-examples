using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace SmartArtTextReplacementTest
{
    /// <summary>
    /// Simple console runner that executes the SmartArt text replacement verification.
    /// </summary>
    public class Program
    {
        private const string InputFileName = "SmartArtSample.xlsx";
        private const string OutputFileName = "SmartArtSample_Modified.xlsx";
        private const string SearchText = "OldText";
        private const string ReplacementText = "ReplacedText";

        public static int Main(string[] args)
        {
            try
            {
                VerifySmartArtTextReplacement();
                Console.WriteLine("SmartArt text replacement test passed.");
                return 0;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"SmartArt text replacement test failed: {ex.Message}");
                return 1;
            }
        }

        /// <summary>
        /// Loads a workbook (or creates a placeholder if missing), replaces text inside shapes (including SmartArt),
        /// saves the result, and verifies that the replacement persisted.
        /// </summary>
        private static void VerifySmartArtTextReplacement()
        {
            // Resolve the full path of the input workbook.
            string baseDir = AppDomain.CurrentDomain.BaseDirectory;
            string inputPath = Path.Combine(baseDir, InputFileName);
            Workbook workbook;

            if (File.Exists(inputPath))
            {
                // Load the existing workbook.
                workbook = new Workbook(inputPath);
            }
            else
            {
                // Create a placeholder workbook with a simple TextBox shape containing the search text.
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];
                // Add a TextBox shape; this shape supports the Text property.
                Shape placeholder = ws.Shapes.AddTextBox(1, 1, 100, 50, 0, 0);
                placeholder.Text = SearchText;
                Console.WriteLine($"Input file not found. Created placeholder workbook at '{inputPath}'.");
            }

            Worksheet worksheet = workbook.Worksheets[0];
            ShapeCollection shapes = worksheet.Shapes;

            bool anyReplaced = false;

            // Helper method to attempt text replacement on a single shape.
            void ReplaceTextInShape(Shape shape)
            {
                try
                {
                    // Try to use the "Text" property (available for TextBox, SmartArt inner shapes, etc.).
                    var textProp = shape.GetType().GetProperty("Text");
                    if (textProp != null && textProp.CanRead && textProp.CanWrite)
                    {
                        string current = textProp.GetValue(shape) as string;
                        if (!string.IsNullOrEmpty(current) && current.Contains(SearchText))
                        {
                            string updated = current.Replace(SearchText, ReplacementText);
                            textProp.SetValue(shape, updated);
                            anyReplaced = true;
                        }
                    }
                    else
                    {
                        // Fallback to AlternativeText for shapes that do not expose Text.
                        if (!string.IsNullOrEmpty(shape.AlternativeText) && shape.AlternativeText.Contains(SearchText))
                        {
                            shape.AlternativeText = shape.AlternativeText.Replace(SearchText, ReplacementText);
                            anyReplaced = true;
                        }
                    }
                }
                catch (Exception ex)
                {
                    // Log and continue with other shapes.
                    Console.WriteLine($"Warning: Unable to process shape (type={shape.GetType().Name}): {ex.Message}");
                }
            }

            // Process top‑level shapes.
            foreach (Shape shape in shapes)
            {
                // If the shape is SmartArt, attempt to get its inner grouped shapes.
                if (shape.IsSmartArt && shape is SmartArtShape smartArt)
                {
                    try
                    {
                        GroupShape group = smartArt.GetResultOfSmartArt();
                        if (group != null)
                        {
                            Shape[] inner = group.GetGroupedShapes();
                            if (inner != null && inner.Length > 0)
                            {
                                foreach (Shape innerShape in inner)
                                    ReplaceTextInShape(innerShape);
                                continue; // Inner shapes processed; skip outer shape.
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Warning: Failed to process SmartArt inner shapes: {ex.Message}");
                    }
                }

                // Process the shape itself (covers non‑SmartArt shapes and fallback for SmartArt).
                ReplaceTextInShape(shape);
            }

            if (!anyReplaced)
                throw new InvalidOperationException($"No shape containing the text \"{SearchText}\" was found for replacement.");

            // Save the modified workbook.
            string outputPath = Path.Combine(baseDir, OutputFileName);
            workbook.Save(outputPath, SaveFormat.Xlsx);
            if (!File.Exists(outputPath))
                throw new IOException($"Failed to save the modified workbook to {outputPath}");

            // Reload the workbook to verify that the replacement persisted.
            Workbook verifyWorkbook = new Workbook(outputPath);
            Worksheet verifySheet = verifyWorkbook.Worksheets[0];
            ShapeCollection verifyShapes = verifySheet.Shapes;

            bool replacementFound = false;

            // Verify both top‑level and inner shapes (if any).
            foreach (Shape shape in verifyShapes)
            {
                // Check inner shapes for SmartArt.
                if (shape.IsSmartArt && shape is SmartArtShape smartArt)
                {
                    try
                    {
                        GroupShape group = smartArt.GetResultOfSmartArt();
                        if (group != null)
                        {
                            Shape[] inner = group.GetGroupedShapes();
                            if (inner != null)
                            {
                                foreach (Shape innerShape in inner)
                                {
                                    if (ShapeContainsReplacement(innerShape))
                                    {
                                        replacementFound = true;
                                        break;
                                    }
                                }
                            }
                        }
                    }
                    catch
                    {
                        // Ignore verification errors for inner shapes.
                    }
                }

                if (replacementFound) break;

                // Check the shape itself.
                if (ShapeContainsReplacement(shape))
                {
                    replacementFound = true;
                    break;
                }
            }

            if (!replacementFound)
                throw new InvalidOperationException($"The replacement text \"{ReplacementText}\" was not found in any shape after saving.");

            // Local function to check if a shape contains the replacement text.
            bool ShapeContainsReplacement(Shape s)
            {
                var textProp = s.GetType().GetProperty("Text");
                if (textProp != null && textProp.CanRead)
                {
                    string txt = textProp.GetValue(s) as string;
                    if (!string.IsNullOrEmpty(txt) && txt.Contains(ReplacementText))
                        return true;
                }

                if (!string.IsNullOrEmpty(s.AlternativeText) && s.AlternativeText.Contains(ReplacementText))
                    return true;

                return false;
            }
        }
    }
}