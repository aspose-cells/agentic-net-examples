// Title: Batch apply a tiled BlueTissuePaper texture fill to a named shape in multiple Excel workbooks with Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells set texture fill with tiling on a shape across many workbooks | how to batch apply a BlueTissuePaper texture to a specific shape in all Excel files using Aspose.Cells | iterate through a folder of .xlsx files and change shape fill to tiled texture with Aspose.Cells | search for a shape by name and apply tiled texture fill in C# with Aspose.Cells | use TilePicOption to scale tiled texture fill on a shape in multiple Excel workbooks
// Tags: batch texture fill Aspose.Cells | shape fill type texture Aspose.Cells | apply BlueTissuePaper texture Aspose.Cells | named shape texture fill Aspose.Cells | TilePicOption scaling Aspose.Cells | process multiple workbooks Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace BatchTextureTiling
{
    // The C# program takes input and output folder paths, scans the input folder for supported Excel files, loads each workbook, locates a shape named "TargetShape" (or falls back to the first shape), sets its fill to a BlueTissuePaper texture with tiling enabled and 50% scaling via TilePicOption, and saves the modified workbook as an .xlsx file in the output folder.
    class Program
    {
        static void Main(string[] args)
        {
            // Expect two arguments: input folder and output folder
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: BatchTextureTiling <inputFolder> <outputFolder>");
                return;
            }

            string inputFolder = args[0];
            string outputFolder = args[1];

            if (!Directory.Exists(inputFolder))
            {
                Console.WriteLine($"Input folder does not exist: {inputFolder}");
                return;
            }

            if (!Directory.Exists(outputFolder))
            {
                try
                {
                    Directory.CreateDirectory(outputFolder);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to create output folder: {outputFolder}. Error: {ex.Message}");
                    return;
                }
            }

            // Supported workbook extensions
            string[] supportedExtensions = new[] { ".xlsx", ".xls", ".xlsm", ".xlsb", ".ods" };
            string[] files = Directory.GetFiles(inputFolder);

            foreach (string filePath in files)
            {
                string ext = Path.GetExtension(filePath);
                // Skip files with unsupported extensions (case‑insensitive)
                if (!Array.Exists(supportedExtensions, e => e.Equals(ext, StringComparison.OrdinalIgnoreCase)))
                {
                    continue;
                }

                try
                {
                    Console.WriteLine($"Processing file: {Path.GetFileName(filePath)}");

                    // Ensure the file actually exists before loading
                    if (!File.Exists(filePath))
                    {
                        Console.WriteLine($"File not found: {filePath}. Skipping.");
                        continue;
                    }

                    // Load the workbook
                    Workbook workbook = new Workbook(filePath);

                    // Choose the first worksheet (adjust as needed)
                    Worksheet worksheet = workbook.Worksheets[0];

                    // Attempt to find a shape named "TargetShape". If not found, use the first shape.
                    Shape targetShape = null;
                    const string targetShapeName = "TargetShape";

                    // Search by name (case‑insensitive)
                    foreach (Shape shape in worksheet.Shapes)
                    {
                        if (string.Equals(shape.Name, targetShapeName, StringComparison.OrdinalIgnoreCase))
                        {
                            targetShape = shape;
                            break;
                        }
                    }

                    // Fallback to first shape if named shape is absent
                    if (targetShape == null && worksheet.Shapes.Count > 0)
                    {
                        targetShape = worksheet.Shapes[0];
                        Console.WriteLine($"Named shape \"{targetShapeName}\" not found. Using first shape: \"{targetShape.Name}\".");
                    }

                    if (targetShape == null)
                    {
                        Console.WriteLine("No shapes found in the worksheet. Skipping this workbook.");
                        continue;
                    }

                    // Apply texture fill with tiling
                    targetShape.Fill.FillType = FillType.Texture;
                    TextureFill textureFill = targetShape.Fill.TextureFill;

                    // Choose a built‑in texture type (adjust as required)
                    textureFill.Type = TextureType.BlueTissuePaper;

                    // Enable tiling
                    textureFill.IsTiling = true;

                    // Optional: configure tile options (scale, offset, etc.)
                    TilePicOption tileOptions = new TilePicOption
                    {
                        ScaleX = 0.5,   // 50% width scaling
                        ScaleY = 0.5,   // 50% height scaling
                        OffsetX = 0,    // No horizontal offset
                        OffsetY = 0     // No vertical offset
                    };
                    textureFill.TilePicOption = tileOptions;

                    // Save the modified workbook to the output folder
                    string outputPath = Path.Combine(outputFolder, Path.GetFileName(filePath));
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Saved modified workbook to: {outputPath}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error processing file \"{filePath}\": {ex.Message}");
                }
            }

            Console.WriteLine("Batch processing completed.");
        }
    }
}
