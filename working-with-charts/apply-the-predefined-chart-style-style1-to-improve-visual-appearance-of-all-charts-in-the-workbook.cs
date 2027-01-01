// Title: Apply the predefined 'Style1' chart style to every chart in an Excel workbook with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells set chart style to Style1 for all charts in a workbook | how to programmatically apply a predefined chart style to each chart using Aspose.Cells | bulk update chart.Style property for multiple worksheets in Aspose.Cells | example of iterating through worksheets and charts to change style in Aspose.Cells .NET | Aspose.Cells chart formatting – apply Style1 to all charts in an XLSX file
// Tags: Aspose.Cells chart style property | apply predefined chart style to Excel charts C# | bulk chart formatting with Aspose.Cells | set chart.Style index in .NET workbook | iterate worksheets and charts Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ApplyChartStyle
{
    // The C# program loads an Excel file, loops through every worksheet and each chart it contains, sets the chart's Style property to the predefined Style1 (index 1), handles any styling errors, ensures the output folder exists, and saves the updated workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath = (args.Length >= 1 && !string.IsNullOrWhiteSpace(args[0]))
                ? args[0]
                : "input.xlsx";

            string outputPath = (args.Length >= 2 && !string.IsNullOrWhiteSpace(args[1]))
                ? args[1]
                : "output.xlsx";

            // Validate input file existence
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Iterate through all worksheets and apply Style1 (style index 1) to each chart
                foreach (Worksheet worksheet in workbook.Worksheets)
                {
                    foreach (Chart chart in worksheet.Charts)
                    {
                        try
                        {
                            // Apply predefined chart style (Style1 corresponds to index 1)
                            chart.Style = 1;
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"Failed to apply style to chart \"{chart.Name}\": {ex.Message}");
                        }
                    }
                }

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"All charts have been styled with 'Style1' and saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
