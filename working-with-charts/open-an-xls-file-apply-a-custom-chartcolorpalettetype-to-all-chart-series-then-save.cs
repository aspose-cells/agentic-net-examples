// Title: Apply a monochromatic ChartColorPaletteType to every chart series in an XLS workbook using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# change all chart series colors to a monochrome palette in an XLS file | How to set ChartColorPaletteType for every chart in a workbook using Aspose.Cells .NET | Programmatically apply a custom color palette to Excel charts with Aspose.Cells | Iterate through worksheets and charts to modify series colors in C# | Save an XLS workbook after updating chart colors with Aspose.Cells
// Tags: Aspose.Cells chart series color palette | C# set ChartColorPaletteType for XLS charts | apply monochromatic palette to Excel charts | iterate worksheets and charts Aspose.Cells | save XLS workbook after chart color modification

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ApplyChartColorPalette
{
    // The example loads an existing XLS workbook, loops through each worksheet and its charts, applies ChartColorPaletteType.MonochromaticPalette6 to all series via ChangeColors, and saves the workbook back to XLS format using XlsSaveOptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath = args.Length > 0 ? args[0] : "input.xls";
            string outputPath = args.Length > 1 ? args[1] : "output.xls";

            // Validate input file existence
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook from the XLS file
                Workbook workbook = new Workbook(inputPath);

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Iterate through all charts in the worksheet
                    foreach (Chart chart in sheet.Charts)
                    {
                        // Apply a monochromatic color palette to all series in the chart
                        // Choose any palette you need; here we use MonochromaticPalette6
                        chart.NSeries.ChangeColors(ChartColorPaletteType.MonochromaticPalette6);
                        Console.WriteLine($"Applied MonochromaticPalette6 to chart \"{chart.Name}\" in worksheet \"{sheet.Name}\".");
                    }
                }

                // Save the modified workbook using XlsSaveOptions to preserve the XLS format
                XlsSaveOptions saveOptions = new XlsSaveOptions();
                workbook.Save(outputPath, saveOptions);

                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An error occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
