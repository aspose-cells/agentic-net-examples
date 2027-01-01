using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace SmartArtBatchReplace
{
    class Program
    {
        /// <summary>
        /// Replaces all occurrences of a placeholder text inside SmartArt shapes across every worksheet
        /// in the specified workbook. The SmartArt is first converted to a GroupShape so that its
        /// constituent shapes (which hold the actual text) can be edited.
        /// </summary>
        /// <param name="inputFile">Full path to the source workbook (must contain SmartArt).</param>
        /// <param name="placeholder">Text to be searched for inside SmartArt.</param>
        /// <param name="newText">Text that will replace the placeholder.</param>
        /// <param name="outputFile">Full path where the modified workbook will be saved.</param>
        static void ReplaceSmartArtText(string inputFile, string placeholder, string newText, string outputFile)
        {
            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"[Error] Input file not found: {inputFile}");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputFile);

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Iterate through all shapes on the worksheet
                    foreach (Shape shape in sheet.Shapes)
                    {
                        // Identify SmartArt shapes
                        if (shape.IsSmartArt && shape is SmartArtShape smartArt)
                        {
                            // Convert the SmartArt to a GroupShape (the actual editable objects)
                            GroupShape group = smartArt.GetResultOfSmartArt();

                            if (group == null)
                            {
                                Console.WriteLine($"[Warning] SmartArt on sheet \"{sheet.Name}\" could not be converted to a GroupShape.");
                                continue;
                            }

                            // Get the individual shapes that belong to the group
                            Shape[] innerShapes = group.GetGroupedShapes();

                            // Walk through every shape inside the group
                            foreach (Shape innerShape in innerShapes)
                            {
                                // Most text‑bearing shapes expose a Text property
                                if (!string.IsNullOrEmpty(innerShape.Text) && innerShape.Text.Contains(placeholder))
                                {
                                    string original = innerShape.Text;
                                    innerShape.Text = original.Replace(placeholder, newText);
                                    Console.WriteLine($"Replaced text in sheet \"{sheet.Name}\": \"{original}\" => \"{innerShape.Text}\"");
                                }
                            }
                        }
                    }
                }

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputFile);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the modified workbook
                workbook.Save(outputFile);
                Console.WriteLine($"Workbook saved to \"{outputFile}\"");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        static void Main(string[] args)
        {
            // Example usage:
            // Adjust these paths as needed for your environment.
            string inputPath = "SmartArtSample.xlsx";                 // source workbook containing SmartArt
            string outputPath = "SmartArtSample_Modified.xlsx";       // destination workbook
            string placeholder = "OldCompanyName";                    // text to look for inside SmartArt
            string replacement = "NewCompanyName";                    // text to replace with

            try
            {
                ReplaceSmartArtText(inputPath, placeholder, replacement, outputPath);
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