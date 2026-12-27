using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsChartPaletteDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (adjust as needed)
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            try
            {
                // Verify that the input file exists to avoid FileNotFoundException
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found.");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook \"{inputPath}\" loaded successfully.");

                // -----------------------------------------------------------------
                // 1. Define a custom palette (max 56 entries). Here we define 8 colors.
                // -----------------------------------------------------------------
                Color[] customPalette = new Color[]
                {
                    Color.FromArgb(255,  70, 130, 180), // SteelBlue
                    Color.FromArgb(255,  34, 139,  34), // ForestGreen
                    Color.FromArgb(255, 220,  20,  60), // Crimson
                    Color.FromArgb(255, 255, 140,   0), // DarkOrange
                    Color.FromArgb(255, 138,  43, 226), // BlueViolet
                    Color.FromArgb(255, 255, 215,   0), // Gold
                    Color.FromArgb(255,   0, 191, 255), // DeepSkyBlue
                    Color.FromArgb(255, 199,  21, 133)  // MediumVioletRed
                };

                // Apply the custom colors to the workbook palette (indices 0..customPalette.Length-1)
                for (int i = 0; i < customPalette.Length; i++)
                {
                    workbook.ChangePalette(customPalette[i], i);
                }
                Console.WriteLine("Custom palette applied to the workbook.");

                // -----------------------------------------------------------------
                // 2. Replace existing chart series colors with the custom palette.
                // -----------------------------------------------------------------
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    foreach (Chart chart in sheet.Charts)
                    {
                        Console.WriteLine($"Processing chart \"{chart.Name}\" on sheet \"{sheet.Name}\".");

                        try
                        {
                            // NSeries is the collection of series in a chart
                            for (int s = 0; s < chart.NSeries.Count; s++)
                            {
                                Series series = chart.NSeries[s];

                                // Choose a palette color based on series index (wrap around if more series than colors)
                                Color paletteColor = customPalette[s % customPalette.Length];

                                // Set the fill color of the series
                                series.Area.ForegroundColor = paletteColor;

                                // Set the border color of the series (optional but makes the change obvious)
                                series.Border.Color = paletteColor;

                                Console.WriteLine($"  Series {s} color set to RGB({paletteColor.R},{paletteColor.G},{paletteColor.B}).");
                            }
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"Error processing chart \"{chart.Name}\": {ex.Message}");
                        }
                    }
                }

                // -----------------------------------------------------------------
                // 3. Save the modified workbook as XLSX.
                // -----------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved with updated chart colors to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}