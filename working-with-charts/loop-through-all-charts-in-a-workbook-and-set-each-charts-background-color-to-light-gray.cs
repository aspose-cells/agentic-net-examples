// Title: Set every chart's background color to light gray in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells set chart background color for all charts in a workbook | loop through worksheets and change chart area color to light gray with Aspose.Cells | apply uniform chart background color in Excel file using Aspose.Cells .NET | Aspose.Cells change chart area background to LightGray programmatically | batch update chart background colors in Excel using C# Aspose.Cells
// Tags: chartarea backgroundcolor Aspose.Cells | iterate charts workbook C# | apply lightgray background to Excel charts | bulk chart formatting Aspose.Cells .NET | set chart background color programmatically

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace SetChartBackgroundColor
{
    // The C# program loads an Excel workbook with Aspose.Cells, iterates through each worksheet and every chart it contains, sets the ChartArea background color to LightGray, ensures the output path exists, saves the modified file, and reports any processing errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate command‑line arguments.
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: SetChartBackgroundColor <input.xlsx> <output.xlsx>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            // Verify that the input file exists.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
                return;
            }

            try
            {
                // Load the workbook from the specified file.
                Workbook workbook = new Workbook(inputPath);

                // Iterate through every worksheet.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Iterate through every chart on the worksheet.
                    foreach (Chart chart in sheet.Charts)
                    {
                        // Set the chart's background color (ChartArea) to light gray.
                        chart.ChartArea.Area.BackgroundColor = Color.LightGray;
                    }
                }

                // Ensure the output directory exists.
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the modified workbook.
                workbook.Save(outputPath);
                Console.WriteLine($"All chart backgrounds set to light gray and saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
