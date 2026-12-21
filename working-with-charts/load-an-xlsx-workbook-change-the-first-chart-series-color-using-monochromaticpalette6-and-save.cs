// Title: Apply MonochromaticPalette6 to the first chart in an XLSX workbook using Aspose.Cells for .NET (C#)
// Common Searches: how to change chart series colors to a monochrome palette with Aspose.Cells C# | Aspose.Cells C# set MonochromaticPalette6 for first worksheet chart | programmatically update Excel chart color palette using Aspose.Cells .NET | C# code to apply MonochromaticPalette6 to chart series in an XLSX workbook | using Aspose.Cells to modify chart colors in a loaded workbook
// Tags: Aspose.Cells ChangeColors chart series | MonochromaticPalette6 palette for Excel chart | C# load XLSX workbook Aspose.Cells | first worksheet chart color update | programmatic Excel chart styling .NET

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The example loads an XLSX workbook, verifies that the first worksheet contains a chart, applies the MonochromaticPalette6 color palette to all series of that chart via Chart.NSeries.ChangeColors, and saves the modified workbook to a new file.
class Program
{
    static void Main(string[] args)
    {
        // Paths – adjust as needed
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        try
        {
            // Load the XLSX workbook
            Workbook workbook = new Workbook(inputPath);
            Console.WriteLine($"Loaded workbook from \"{inputPath}\".");

            // Access the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Verify that the worksheet contains at least one chart
            if (worksheet.Charts.Count == 0)
            {
                Console.WriteLine("The first worksheet does not contain any charts. No changes applied.");
                return;
            }

            // Get the first chart in the worksheet
            Chart chart = worksheet.Charts[0];
            Console.WriteLine($"Found chart of type {chart.Type}.");

            // Change the color palette of the series to MonochromaticPalette6
            // This method applies the palette to all series in the collection.
            chart.NSeries.ChangeColors(ChartColorPaletteType.MonochromaticPalette6);
            Console.WriteLine("Applied MonochromaticPalette6 to the chart series.");

            // Save the modified workbook
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
            Console.WriteLine(ex.StackTrace);
        }
    }
}
