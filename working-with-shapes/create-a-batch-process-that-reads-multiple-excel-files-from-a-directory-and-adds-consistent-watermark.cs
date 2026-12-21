// Title: Add a diagonal CONFIDENTIAL WordArt watermark to multiple Excel workbooks in a batch using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells batch add diagonal WordArt watermark to all worksheets in a folder | How to apply a semi‑transparent CONFIDENTIAL watermark to multiple Excel files with Aspose.Cells | Aspose.Cells program to process .xlsx, .xls, .xlsm files and insert WordArt watermark | Save watermarked Excel workbooks while preserving original format using Aspose.Cells C# | Command‑line tool for bulk watermarking Excel workbooks with Aspose.Cells
// Tags: Aspose.Cells batch watermarking | WordArt shape insertion Excel C# | diagonal semi‑transparent watermark Excel | process multiple Excel files Aspose.Cells | maintain original workbook format Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace BatchWatermark
{
    // The C# utility scans a specified directory for .xlsx, .xls, and .xlsm files, loads each workbook with Aspose.Cells, adds a semi‑transparent diagonal WordArt shape containing the text "CONFIDENTIAL" to every worksheet, and saves the modified files to an output folder (or overwrites the originals), keeping each workbook's original file format.
    class Program
    {
        /// <param name="args">
        /// args[0] - Input directory containing Excel files (required)
        /// args[1] - Output directory where watermarked files will be saved (optional; if omitted, files are overwritten)
        /// </param>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: BatchWatermark <inputDirectory> [outputDirectory]");
                return;
            }

            string inputDir = args[0];
            string outputDir = args.Length > 1 ? args[1] : inputDir; // default to in‑place overwrite

            if (!Directory.Exists(inputDir))
            {
                Console.WriteLine($"Error: Input directory \"{inputDir}\" does not exist.");
                return;
            }

            if (!Directory.Exists(outputDir))
            {
                try
                {
                    Directory.CreateDirectory(outputDir);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error: Could not create output directory \"{outputDir}\". {ex.Message}");
                    return;
                }
            }

            // Get all Excel files (xlsx, xls, xlsm) in the input directory (non‑recursive)
            string[] excelFiles = Directory.GetFiles(inputDir, "*.*", SearchOption.TopDirectoryOnly);
            int processedCount = 0;

            foreach (string filePath in excelFiles)
            {
                string extension = Path.GetExtension(filePath).ToLowerInvariant();
                if (extension != ".xlsx" && extension != ".xls" && extension != ".xlsm")
                {
                    continue; // skip non‑Excel files
                }

                if (!File.Exists(filePath))
                {
                    Console.WriteLine($"Warning: File not found \"{filePath}\". Skipping.");
                    continue;
                }

                try
                {
                    // Load the workbook
                    Workbook workbook = new Workbook(filePath);

                    // Apply watermark to each worksheet
                    foreach (Worksheet sheet in workbook.Worksheets)
                    {
                        AddWatermarkToWorksheet(sheet);
                    }

                    // Determine output file path
                    string outputFilePath = Path.Combine(outputDir, Path.GetFileName(filePath));

                    // Save the modified workbook (preserve original format)
                    workbook.Save(outputFilePath);
                    Console.WriteLine($"Processed: {Path.GetFileName(filePath)} -> {outputFilePath}");
                    processedCount++;
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to process \"{Path.GetFileName(filePath)}\": {ex.Message}");
                }
            }

            Console.WriteLine($"Batch completed. {processedCount} file(s) processed.");
        }

        /// <param name="worksheet">Worksheet to which the watermark will be added.</param>
        private static void AddWatermarkToWorksheet(Worksheet worksheet)
        {
            // Define watermark text and appearance
            const string watermarkText = "CONFIDENTIAL";
            const PresetWordArtStyle style = PresetWordArtStyle.WordArtStyle1;
            const int shapeHeight = 400; // pixel height
            const int shapeWidth = 1200; // pixel width
            const int topOffset = 0;
            const int leftOffset = 0;

            // Add WordArt shape
            Shape watermarkShape = worksheet.Shapes.AddWordArt(
                style,
                watermarkText,
                topOffset,          // top row (pixel offset)
                topOffset,          // top (pixel offset)
                leftOffset,         // left column (pixel offset)
                leftOffset,         // left (pixel offset)
                shapeHeight,
                shapeWidth);

            // Rotate the watermark to a diagonal angle
            watermarkShape.RotationAngle = -45; // degrees

            // Make the watermark semi‑transparent
            watermarkShape.Fill.Transparency = 0.7; // 0 = opaque, 1 = fully transparent

            // Remove outline (if supported)
            if (watermarkShape.Line != null)
            {
                // Some versions expose a LineFormat without IsVisible; setting weight to 0 effectively hides it
                watermarkShape.Line.Weight = 0;
            }

            // Ensure the shape does not move or resize with cells
            watermarkShape.Placement = PlacementType.MoveAndSize;
        }
    }
}
