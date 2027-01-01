using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing; // For ImageType enum

namespace ExtractTiffPalette
{
    class Program
    {
        /// <summary>
        /// Entry point. Expects two arguments:
        /// 1. Path to the source Excel workbook.
        /// 2. Path to the folder where TIFF images will be saved.
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: ExtractTiffPalette <excel-file-path> <output-folder>");
                return;
            }

            string excelPath = args[0];
            string outputFolder = args[1];

            if (!File.Exists(excelPath))
            {
                Console.WriteLine($"Error: Excel file not found at '{excelPath}'.");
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
                    Console.WriteLine($"Error: Could not create output folder. {ex.Message}");
                    return;
                }
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(excelPath);
                Console.WriteLine($"Workbook loaded. Sheets count: {workbook.Worksheets.Count}");

                // Iterate through each worksheet
                for (int i = 0; i < workbook.Worksheets.Count; i++)
                {
                    Worksheet sheet = workbook.Worksheets[i];
                    string sheetName = sheet.Name;
                    Console.WriteLine($"\nProcessing sheet [{i}] \"{sheetName}\"...");

                    // Configure TIFF rendering options
                    ImageOrPrintOptions options = new ImageOrPrintOptions
                    {
                        ImageType = ImageType.Tiff,               // Correct enum reference
                        TiffColorDepth = ColorDepth.Format8bpp,   // 8‑bit palette
                        TiffCompression = TiffCompression.CompressionLZW,
                        HorizontalResolution = 150,
                        VerticalResolution = 150
                    };

                    // Render the sheet to a TIFF file
                    string tiffPath = Path.Combine(outputFolder, $"{SanitizeFileName(sheetName)}.tiff");
                    try
                    {
                        SheetRender renderer = new SheetRender(sheet, options);
                        renderer.ToTiff(tiffPath);
                        Console.WriteLine($"Saved TIFF: {tiffPath}");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"  Error rendering TIFF for sheet \"{sheetName}\": {ex.Message}");
                        continue;
                    }

                    // Extract palette and dominant colors from the generated TIFF
                    if (File.Exists(tiffPath))
                    {
                        AnalyzeTiffPalette(tiffPath);
                    }
                    else
                    {
                        Console.WriteLine("  TIFF file was not created; skipping palette analysis.");
                    }
                }

                Console.WriteLine("\nProcessing completed.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }

#if NETFRAMEWORK
        /// <summary>
        /// Loads a TIFF image, extracts its palette (if present) and prints the most frequent colors.
        /// </summary>
        private static void AnalyzeTiffPalette(string tiffFilePath)
        {
            try
            {
                using (Bitmap bitmap = new Bitmap(tiffFilePath))
                {
                    // Check if the image uses a palette
                    if (bitmap.PixelFormat != PixelFormat.Format8bppIndexed && bitmap.Palette.Entries.Length == 0)
                    {
                        Console.WriteLine("  Image does not use an indexed palette (likely true‑color). Skipping palette analysis.");
                        return;
                    }

                    // Retrieve the palette entries
                    Color[] palette = bitmap.Palette.Entries;
                    Console.WriteLine($"  Palette entries count: {palette.Length}");

                    // Build a frequency map of actual pixel colors (mapped through the palette)
                    Dictionary<Color, int> colorFrequency = new Dictionary<Color, int>();
                    for (int y = 0; y < bitmap.Height; y++)
                    {
                        for (int x = 0; x < bitmap.Width; x++)
                        {
                            // For indexed images, GetPixel returns the actual color after palette lookup
                            Color pixelColor = bitmap.GetPixel(x, y);
                            if (colorFrequency.ContainsKey(pixelColor))
                                colorFrequency[pixelColor]++;
                            else
                                colorFrequency[pixelColor] = 1;
                        }
                    }

                    // Determine top 5 dominant colors
                    int topN = 5;
                    var topColors = new List<KeyValuePair<Color, int>>(colorFrequency);
                    topColors.Sort((a, b) => b.Value.CompareTo(a.Value));

                    Console.WriteLine($"  Top {topN} dominant colors (by pixel count):");
                    for (int i = 0; i < Math.Min(topN, topColors.Count); i++)
                    {
                        var kv = topColors[i];
                        Console.WriteLine($"    #{i + 1}: ARGB({kv.Key.A},{kv.Key.R},{kv.Key.G},{kv.Key.B}) - {kv.Value} pixels");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"  Error analyzing TIFF palette: {ex.Message}");
            }
        }
#else
        /// <summary>
        /// Palette analysis is not supported on this platform (System.Drawing unavailable).
        /// </summary>
        private static void AnalyzeTiffPalette(string tiffFilePath)
        {
            Console.WriteLine("  Palette analysis skipped (System.Drawing not available on this platform).");
        }
#endif

        /// <summary>
        /// Removes characters that are invalid in file names.
        /// </summary>
        private static string SanitizeFileName(string name)
        {
            foreach (char c in Path.GetInvalidFileNameChars())
            {
                name = name.Replace(c, '_');
            }
            return name;
        }
    }
}