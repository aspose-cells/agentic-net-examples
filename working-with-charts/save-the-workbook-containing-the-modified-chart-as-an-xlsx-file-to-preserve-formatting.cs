// Title: Save a modified Excel chart to a new XLSX file using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells how to change chart title and save workbook as XLSX | Aspose.Cells modify first chart type to column and preserve formatting on save | Update Excel chart series fill color with Aspose.Cells and export to new file | Load existing XLSX, edit chart properties, and save with Aspose.Cells in .NET | Aspose.Cells example for editing chart and saving workbook without losing formatting
// Tags: chart title update Aspose.Cells C# | convert chart type to column Aspose.Cells | apply series fill color LightSeaGreen Aspose.Cells | save workbook as xlsx with chart formatting Aspose.Cells | load and edit Excel chart Aspose.Cells .NET

using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsChartSaveExample
{
    // Loads an existing XLSX workbook, changes the first chart's title, switches its type to Column, sets the first series fill color to LightSeaGreen, and saves the modified workbook as a new XLSX file while preserving chart formatting.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output files.
            string inputFilePath = "input.xlsx";
            string outputFilePath = "output_modified.xlsx";

            // Validate input file existence.
            if (!File.Exists(inputFilePath))
            {
                Console.WriteLine($"Error: Input file \"{inputFilePath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook from the input file.
                Workbook workbook = new Workbook(inputFilePath);

                // Access the first worksheet.
                Worksheet worksheet = workbook.Worksheets[0];

                // Ensure the worksheet contains at least one chart.
                if (worksheet.Charts.Count == 0)
                {
                    Console.WriteLine("The worksheet does not contain any charts to modify.");
                }
                else
                {
                    try
                    {
                        // Get the first chart.
                        Chart chart = worksheet.Charts[0];

                        // Modify the chart title.
                        chart.Title.Text = "Modified Chart Title";

                        // Change the chart type to Column.
                        chart.Type = ChartType.Column;

                        // Change fill color for the first series, if it exists.
                        if (chart.NSeries.Count > 0)
                        {
                            chart.NSeries[0].Area.ForegroundColor = Color.LightSeaGreen;
                        }

                        Console.WriteLine("Chart modifications applied successfully.");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine("An error occurred while modifying the chart:");
                        Console.WriteLine(ex.Message);
                    }
                }

                // Save the modified workbook as XLSX.
                workbook.Save(outputFilePath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputFilePath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
