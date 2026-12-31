using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace ExportWorksheetShapesToSvg
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source Excel file
            const string inputFile = "input.xlsx";

            // Directory where SVG files will be saved
            const string outputDir = "ShapesSvg";

            // Validate input file existence
            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Error: Input file \"{inputFile}\" not found.");
                return;
            }

            // Ensure output directory exists
            Directory.CreateDirectory(outputDir);

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputFile);

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Console.WriteLine($"Processing worksheet: {sheet.Name}");

                    ShapeCollection shapes = sheet.Shapes;

                    if (shapes == null || shapes.Count == 0)
                    {
                        Console.WriteLine("  No shapes found on this sheet.");
                        continue;
                    }

                    // Prepare SVG rendering options
                    ImageOrPrintOptions svgOptions = new ImageOrPrintOptions
                    {
                        ImageType = ImageType.Svg,
                        OnePagePerSheet = true,
                        // Use deprecated property to set CSS prefix (current API does not expose SvgImageOptions)
                        SvgCssPrefix = "shape_"
                    };

                    // Export each shape individually
                    for (int i = 0; i < shapes.Count; i++)
                    {
                        Shape shape = shapes[i];
                        string safeShapeName = MakeFileSystemSafeName(shape.Name);
                        if (string.IsNullOrWhiteSpace(safeShapeName))
                        {
                            safeShapeName = $"Shape_{i + 1}";
                        }

                        string outputPath = Path.Combine(outputDir, $"{sheet.Name}_{safeShapeName}.svg");

                        try
                        {
                            // Render the shape as SVG
                            shape.ToImage(outputPath, svgOptions);
                            Console.WriteLine($"  Exported shape \"{shape.Name}\" to \"{outputPath}\"");
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"  Failed to export shape \"{shape.Name}\": {ex.Message}");
                        }
                    }
                }

                Console.WriteLine("Shape export completed.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }

        /// <summary>
        /// Creates a file‑system safe string from a shape name by removing or replacing invalid characters.
        /// </summary>
        private static string MakeFileSystemSafeName(string name)
        {
            if (string.IsNullOrEmpty(name))
                return string.Empty;

            char[] invalidChars = Path.GetInvalidFileNameChars();
            foreach (char c in invalidChars)
            {
                name = name.Replace(c, '_');
            }

            // Trim whitespace and limit length to avoid path issues
            name = name.Trim();
            return name.Length <= 100 ? name : name.Substring(0, 100);
        }
    }
}