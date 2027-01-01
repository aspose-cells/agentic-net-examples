// Title: Update a chart's color palette to MonochromaticPalette6 in an existing XLS workbook using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# change chart series colors to MonochromaticPalette6 in an XLS file | How to apply a monochrome color theme to a chart in an existing XLS workbook with Aspose.Cells | Programmatically set chart color palette to MonochromaticPalette6 using Aspose.Cells for .NET | C# load XLS, modify chart theme colors, and save with Aspose.Cells | Change chart theme colors in legacy XLS format using Aspose.Cells chart API
// Tags: chart color palette modification Aspose.Cells | apply monochromatic palette to chart series C# | update chart theme in legacy XLS format | Aspose.Cells XlsSaveOptions retain chart styling | programmatic chart theming with Aspose.Cells .NET

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsChartThemeDemo
{
    // The example loads an existing XLS workbook, accesses the first worksheet and its first chart, changes the chart's series colors to the MonochromaticPalette6 palette via Chart.NSeries.ChangeColors, and saves the workbook back to XLS using XlsSaveOptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths.
            // You can modify these paths or pass them as command‑line arguments.
            string inputPath = "input.xls";
            string outputPath = "output.xls";

            // If arguments are supplied, use them.
            if (args.Length >= 1)
                inputPath = args[0];
            if (args.Length >= 2)
                outputPath = args[1];

            try
            {
                // Load the existing XLS workbook.
                Workbook workbook = new Workbook(inputPath);

                // Ensure the workbook contains at least one worksheet.
                if (workbook.Worksheets.Count == 0)
                {
                    Console.WriteLine("The workbook does not contain any worksheets.");
                    return;
                }

                // Use the first worksheet (you can change the index if needed).
                Worksheet sheet = workbook.Worksheets[0];

                // Ensure the worksheet contains at least one chart.
                if (sheet.Charts.Count == 0)
                {
                    Console.WriteLine($"Worksheet \"{sheet.Name}\" does not contain any charts.");
                    return;
                }

                // Get the first chart in the worksheet.
                Chart chart = sheet.Charts[0];

                // Change the color palette of the chart's series collection
                // to the monochromatic palette based on Accent6 (value 6).
                chart.NSeries.ChangeColors(ChartColorPaletteType.MonochromaticPalette6);

                // Save the workbook as an XLS file using XlsSaveOptions.
                XlsSaveOptions saveOptions = new XlsSaveOptions();
                workbook.Save(outputPath, saveOptions);

                Console.WriteLine($"Chart theme colors updated successfully. Saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
