using System;
using System.IO;
using System.Collections.Generic;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main(string[] args)
    {
        // Expect two arguments: input folder and output folder
        if (args.Length < 2)
        {
            Console.WriteLine("Usage: Program.exe <inputFolder> <outputFolder>");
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
                Console.WriteLine($"Created output folder: {outputFolder}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create output folder: {ex.Message}");
                return;
            }
        }

        // Find all .xlsx files recursively
        string[] excelFiles = Directory.GetFiles(inputFolder, "*.xlsx", SearchOption.AllDirectories);
        Console.WriteLine($"Found {excelFiles.Length} Excel file(s) to process.");

        foreach (string filePath in excelFiles)
        {
            try
            {
                Console.WriteLine($"Processing file: {filePath}");
                Workbook workbook = new Workbook(filePath);
                bool anySmartArtConverted = false;

                // Iterate through each worksheet
                foreach (Worksheet worksheet in workbook.Worksheets)
                {
                    ShapeCollection shapes = worksheet.Shapes;

                    // Collect SmartArt shapes first to avoid modifying collection during enumeration
                    List<Shape> smartArtShapes = new List<Shape>();
                    foreach (Shape shape in shapes)
                    {
                        if (shape.IsSmartArt)
                        {
                            smartArtShapes.Add(shape);
                        }
                    }

                    // Convert each SmartArt shape to a GroupShape
                    foreach (Shape smartArt in smartArtShapes)
                    {
                        try
                        {
                            GroupShape group = smartArt.GetResultOfSmartArt();
                            if (group != null)
                            {
                                // Preserve original position
                                group.Left = smartArt.Left;
                                group.Top = smartArt.Top;

                                // Remove the original SmartArt shape
                                shapes.Remove(smartArt);
                                anySmartArtConverted = true;
                                Console.WriteLine($"Converted SmartArt in worksheet '{worksheet.Name}' to GroupShape.");
                            }
                            else
                            {
                                Console.WriteLine($"GetResultOfSmartArt returned null for a shape in worksheet '{worksheet.Name}'.");
                            }
                        }
                        catch (Exception innerEx)
                        {
                            Console.WriteLine($"Failed to convert a SmartArt shape in worksheet '{worksheet.Name}': {innerEx.Message}");
                        }
                    }
                }

                // Prepare output file path
                string fileNameWithoutExt = Path.GetFileNameWithoutExtension(filePath);
                string outputFilePath = Path.Combine(outputFolder, $"{fileNameWithoutExt}_converted.xlsx");

                // Save the workbook
                workbook.Save(outputFilePath, SaveFormat.Xlsx);
                Console.WriteLine(anySmartArtConverted
                    ? $"Saved converted workbook to: {outputFilePath}"
                    : $"No SmartArt found. Saved copy to: {outputFilePath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error processing file '{filePath}': {ex.Message}");
            }
        }

        Console.WriteLine("Batch processing completed.");
    }
}