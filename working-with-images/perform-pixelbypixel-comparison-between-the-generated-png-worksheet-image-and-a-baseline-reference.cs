// Title: Perform pixel‑by‑pixel comparison of a worksheet rendered to PNG with a baseline image using Aspose.Cells in C#
// Common Searches: C# compare rendered Excel worksheet PNG to reference image using Aspose.Cells | How to validate Aspose.Cells SheetRender PNG output against a baseline file | Detect pixel differences between two PNG files generated from Excel in .NET | Aspose.Cells generate worksheet image and perform byte‑level comparison in C# | Automated image diff for Excel sheet PNG using Aspose.Cells and C#
// Tags: Aspose.Cells SheetRender PNG comparison | pixel‑level image diff Aspose.Cells | validate generated worksheet PNG against baseline | C# byte array comparison of PNG files | high‑resolution Excel to PNG rendering verification

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace WorksheetImageComparison
{
    // The example loads an Excel workbook, renders the first worksheet to a 300 dpi PNG with Aspose.Cells SheetRender, reads the generated PNG and a baseline PNG as byte arrays, compares their sizes and each byte to count differences, and optionally saves a diff copy when mismatches are found.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args.Length < 2)
                {
                    Console.WriteLine("Usage: WorksheetImageComparison <excelFile> <baselinePng> [generatedPng] [diffPng]");
                    return;
                }

                string excelPath = args[0];
                string baselinePath = args[1];
                string generatedPath = args.Length > 2 ? args[2] : "generated.png";
                string diffPath = args.Length > 3 ? args[3] : "diff.png";

                // Validate input files
                if (!File.Exists(excelPath))
                {
                    Console.WriteLine($"Error: Excel file not found at '{excelPath}'.");
                    return;
                }

                if (!File.Exists(baselinePath))
                {
                    Console.WriteLine($"Error: Baseline image not found at '{baselinePath}'.");
                    return;
                }

                // Load workbook and render first worksheet to PNG
                Workbook workbook = new Workbook(excelPath);
                Worksheet sheet = workbook.Worksheets[0];

                ImageOrPrintOptions options = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Png,
                    OnePagePerSheet = true,
                    HorizontalResolution = 300,
                    VerticalResolution = 300
                };

                SheetRender render = new SheetRender(sheet, options);
                render.ToImage(0, generatedPath);
                Console.WriteLine($"Generated image saved to '{generatedPath}'.");

                // Compare the generated image with the baseline image byte‑by‑byte
                byte[] generatedBytes;
                byte[] baselineBytes;

                try
                {
                    generatedBytes = File.ReadAllBytes(generatedPath);
                    baselineBytes = File.ReadAllBytes(baselinePath);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error reading image files: {ex.Message}");
                    return;
                }

                if (generatedBytes.Length != baselineBytes.Length)
                {
                    Console.WriteLine("Image files differ in size.");
                    Console.WriteLine($"Generated size: {generatedBytes.Length} bytes");
                    Console.WriteLine($"Baseline size : {baselineBytes.Length} bytes");
                    return;
                }

                int diffCount = 0;
                for (int i = 0; i < generatedBytes.Length; i++)
                {
                    if (generatedBytes[i] != baselineBytes[i])
                        diffCount++;
                }

                if (diffCount > 0)
                {
                    Console.WriteLine($"Differences found: {diffCount} byte(s) differ between images.");
                    // Optionally copy the generated image as a diff placeholder
                    try
                    {
                        File.Copy(generatedPath, diffPath, true);
                        Console.WriteLine($"Diff image (copy of generated) saved to '{diffPath}'.");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Failed to save diff image: {ex.Message}");
                    }
                }
                else
                {
                    Console.WriteLine("No differences detected. Images are identical.");
                }

                // Clean up Aspose objects
                render.Dispose();
                workbook.Dispose();
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
