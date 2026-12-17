// Title: Async conversion of Excel workbooks containing WordArt to HTML with parallel gradient processing using Aspose.Cells for .NET
// Common Searches: how to export an Excel file with WordArt to HTML asynchronously using Aspose.Cells | c# generate gradient for WordArt shapes on background threads with Aspose.Cells | asp.net async html save options presentationpreference example | parallel processing of shape gradients before HTML export in Aspose.Cells | convert workbook to html with async Main and Task.Run for shape handling
// Tags: async html export Aspose.Cells | wordart gradient generation parallel C# | htmlsaveoptions presentationpreference setting | task.run shape processing Aspose.Cells | excel to html multi-worksheet export

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace WordArtHtmlAsyncConversion
{
    // The sample loads an Excel workbook, identifies all WordArt shapes, and runs a simulated gradient‑generation routine for each shape on separate threads using Task.Run. After all gradient tasks finish, it saves the workbook to HTML with HtmlSaveOptions configured for presentation‑friendly output and multi‑worksheet export, all orchestrated from an async Main method.
    class Program
    {
        // Entry point – async Main is supported from C# 7.1 onward
        static async Task Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: WordArtHtmlAsyncConversion <input.xlsx> <outputFolder>");
                return;
            }

            string inputPath = args[0];
            string outputFolder = args[1];

            // Ensure input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            // Ensure output folder exists or can be created
            if (!Directory.Exists(outputFolder))
            {
                try
                {
                    Directory.CreateDirectory(outputFolder);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error: Could not create output folder \"{outputFolder}\". {ex.Message}");
                    return;
                }
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook \"{Path.GetFileName(inputPath)}\" loaded successfully.");

                // Find all WordArt shapes across all worksheets
                List<Shape> wordArtShapes = new List<Shape>();
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    foreach (Shape shape in sheet.Shapes)
                    {
                        // IsWordArt is only available for legacy shapes (xls). For newer formats it will be false.
                        if (shape.IsWordArt)
                        {
                            wordArtShapes.Add(shape);
                        }
                    }
                }

                Console.WriteLine($"Found {wordArtShapes.Count} WordArt shape(s) in the workbook.");

                // Process gradient generation for each WordArt shape on a separate thread
                var gradientTasks = wordArtShapes.Select(shape => Task.Run(() => GenerateGradientForShape(shape)));
                await Task.WhenAll(gradientTasks);
                Console.WriteLine("Gradient generation for all WordArt shapes completed.");

                // Prepare HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
                {
                    // Enable a more presentation‑friendly output
                    PresentationPreference = true,
                    // Export each worksheet as a separate HTML file
                    ExportActiveWorksheetOnly = false,
                    // Keep the original workbook's folder structure for resources
                    ExportImagesAsBase64 = false
                    // Note: CssPrefix is not a member of HtmlSaveOptions; omitted.
                };

                // Asynchronously save the workbook as HTML
                string htmlOutputPath = Path.Combine(outputFolder,
                    Path.GetFileNameWithoutExtension(inputPath) + ".html");

                await Task.Run(() => workbook.Save(htmlOutputPath, htmlOptions));
                Console.WriteLine($"Workbook successfully converted to HTML at \"{htmlOutputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred during processing: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="shape">The WordArt shape to process.</param>
        private static void GenerateGradientForShape(Shape shape)
        {
            try
            {
                // Simulate heavy computation (e.g., generating a color ramp)
                const int steps = 256;
                double[] dummyRamp = new double[steps];
                for (int i = 0; i < steps; i++)
                {
                    dummyRamp[i] = Math.Sin(i * Math.PI / steps);
                }

                // Example of how a gradient could be applied (commented out because not all shapes support it)
                // FillFormat fill = shape.Fill;
                // fill.FillType = FillType.Gradient;
                // fill.GradientStyle = GradientStyle.Linear;
                // fill.GradientDegree = 45;
                // fill.SetTwoColorGradient(Color.Red, Color.Blue, GradientStyle.Linear, 45);

                Console.WriteLine($"[Thread {Task.CurrentId}] Gradient generated for shape \"{shape.Name}\" (IsWordArt={shape.IsWordArt}).");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error processing shape \"{shape.Name}\": {ex.Message}");
            }
        }
    }
}
