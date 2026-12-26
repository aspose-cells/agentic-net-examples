using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace WordArtToSvg
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed
            string inputPath = "input_with_wordart.xlsx";
            string outputPath = "output_wordart.svg";

            // Validate input file
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Verify that at least one WordArt shape exists
                bool hasWordArt = false;
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    foreach (Shape shape in sheet.Shapes)
                    {
                        if (shape.IsWordArt)
                        {
                            hasWordArt = true;
                            Console.WriteLine($"Found WordArt shape \"{shape.Name}\" on sheet \"{sheet.Name}\".");
                        }
                    }
                }

                if (!hasWordArt)
                {
                    Console.WriteLine("Warning: No WordArt shapes were detected in the workbook.");
                }

                // Configure SVG save options using ImageSaveOptions
                ImageSaveOptions svgOptions = new ImageSaveOptions(SaveFormat.Svg)
                {
                    // Export each sheet as a separate page (required for proper SVG output)
                    ImageOrPrintOptions = { OnePagePerSheet = true }
                };

                // Set CSS prefix using the newer SvgImageOptions property
                if (svgOptions.ImageOrPrintOptions is SvgImageOptions svgImgOpts)
                {
                    svgImgOpts.CssPrefix = "ws_";
                }

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook as SVG
                workbook.Save(outputPath, svgOptions);
                Console.WriteLine($"Workbook successfully saved as SVG to \"{outputPath}\".");

                // Verify that the SVG contains gradient definitions (linearGradient or radialGradient)
                try
                {
                    string svgContent = File.ReadAllText(outputPath);
                    bool containsGradient = svgContent.Contains("<linearGradient") || svgContent.Contains("<radialGradient");
                    Console.WriteLine($"Gradient definitions present in SVG: {containsGradient}");
                }
                catch (Exception readEx)
                {
                    Console.WriteLine("Failed to read the generated SVG file:");
                    Console.WriteLine(readEx.Message);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}