using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace SmartArtConversionDemo
{
    class Program
    {
        /// <summary>
        /// Entry point of the demo.
        /// Expects the first command‑line argument to be the path of an existing Excel file.
        /// The workbook will be saved as "Converted_{originalFileName}" in the same folder.
        /// </summary>
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: SmartArtConversionDemo <input‑excel‑file>");
                return;
            }

            string inputPath = args[0];
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                return;
            }

            // Prepare output path
            string directory = Path.GetDirectoryName(inputPath) ?? Directory.GetCurrentDirectory();
            string fileNameWithoutExt = Path.GetFileNameWithoutExtension(inputPath);
            string outputPath = Path.Combine(directory, $"Converted_{fileNameWithoutExt}.xlsx");

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook \"{inputPath}\" loaded successfully.");

                // Process each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Console.WriteLine($"Processing worksheet \"{sheet.Name}\"...");

                    ShapeCollection shapes = sheet.Shapes;
                    // Iterate backwards to safely remove items if needed
                    for (int i = shapes.Count - 1; i >= 0; i--)
                    {
                        Shape shape = shapes[i];

                        // Only interested in SmartArt shapes
                        if (!shape.IsSmartArt)
                            continue;

                        Console.WriteLine($"Found SmartArt shape at index {i} (Name: {shape.Name}).");

                        GroupShape groupResult = null;
                        try
                        {
                            // Convert SmartArt to GroupShape
                            groupResult = shape.GetResultOfSmartArt();
                        }
                        catch (Exception ex)
                        {
                            // Aspose.Cells may throw a generic exception for unsupported SmartArt types.
                            Console.WriteLine($"[Warning] Conversion failed for SmartArt shape \"{shape.Name}\": {ex.Message}");
                            continue;
                        }

                        if (groupResult == null)
                        {
                            // Null indicates that the SmartArt type cannot be converted.
                            Console.WriteLine($"[Warning] SmartArt shape \"{shape.Name}\" is of an unsupported type and cannot be converted to a GroupShape.");
                            continue;
                        }

                        // Conversion succeeded – demonstrate a simple modification.
                        Console.WriteLine($"SmartArt shape \"{shape.Name}\" converted to GroupShape (Id: {groupResult.Id}).");

                        // Example modification: move the group 50 points to the right and 20 points down.
                        groupResult.Left += 50;
                        groupResult.Top += 20;

                        // The returned GroupShape is already part of the worksheet,
                        // so no explicit insertion is required.
                        // Optionally, remove the original SmartArt shape if desired.
                        // shapes.RemoveAt(i);
                        // Console.WriteLine($"Removed original SmartArt shape at index {i}.");
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Fatal error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}