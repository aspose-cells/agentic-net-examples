// Title: Apply MonochromaticPalette4 to every chart series in an XLSX workbook with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# change all chart series colors to MonochromaticPalette4 | Set a predefined color palette for every chart in an Excel file using Aspose.Cells .NET | Programmatically apply MonochromaticPalette4 to charts in a workbook with Aspose.Cells | Iterate worksheets and update chart colors in C# using Aspose.Cells | How to use Chart.NSeries.ChangeColors to modify chart palettes in XLSX via Aspose.Cells
// Tags: Aspose.Cells ChangeColors API | apply chart color palette XLSX .NET | update all chart series colors C# | iterate worksheets charts Aspose.Cells | monochrome chart palette Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ChartPaletteUpdater
{
    // The C# program loads an XLSX workbook, loops through each worksheet and its charts, applies the MonochromaticPalette4 palette to every chart series using Chart.NSeries.ChangeColors, and saves the updated workbook, handling command‑line arguments and errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths.
            string inputPath;
            string outputPath;

            if (args.Length >= 2)
            {
                inputPath = args[0];
                outputPath = args[1];
            }
            else
            {
                // Default file names placed in the same directory as the executable.
                inputPath = "input.xlsx";
                outputPath = "output.xlsx";

                Console.WriteLine("Usage: ChartPaletteUpdater.exe <input.xlsx> <output.xlsx>");
                Console.WriteLine("No arguments supplied – using default files:");
                Console.WriteLine($"  Input : {inputPath}");
                Console.WriteLine($"  Output: {outputPath}");
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook loaded from \"{inputPath}\".");

                // Iterate through all worksheets.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Iterate through all charts on the current worksheet.
                    for (int i = 0; i < sheet.Charts.Count; i++)
                    {
                        Chart chart = sheet.Charts[i];

                        // Apply the MonochromaticPalette4 to the entire series collection.
                        chart.NSeries.ChangeColors(ChartColorPaletteType.MonochromaticPalette4);
                        Console.WriteLine($"Applied MonochromaticPalette4 to chart #{i + 1} on worksheet \"{sheet.Name}\".");
                    }
                }

                // Save the modified workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
