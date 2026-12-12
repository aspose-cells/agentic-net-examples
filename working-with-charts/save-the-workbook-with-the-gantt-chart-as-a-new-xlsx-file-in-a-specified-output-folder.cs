// Title: Save an Excel workbook with a Gantt chart as a new XLSX file to a specific output folder using Aspose.Cells for .NET
// Common Searches: how to save an Excel workbook with a chart to a custom folder using Aspose.Cells in C# | Aspose.Cells C# example for loading a workbook and saving it as a new XLSX file in a given directory | C# command‑line program to copy an Excel file containing a Gantt chart to another location with Aspose.Cells | save workbook as _GanttCopy.xlsx in a user‑specified output path using Aspose.Cells | detect charts in a workbook before saving with Aspose.Cells .NET
// Tags: save workbook as xlsx Aspose.Cells .NET | load workbook and enumerate charts Aspose.Cells | create output folder before saving Excel file C# | append custom suffix to Excel filename Aspose.Cells | command‑line Excel copy utility Aspose.Cells C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts; // Required for Chart and ChartType

namespace GanttChartSaver
{
    // The sample validates two command‑line arguments (input workbook path and output folder), ensures the input file exists and the output directory is created, loads the workbook with Aspose.Cells, optionally scans worksheets for any chart, builds a new filename by appending "_GanttCopy.xlsx", saves the workbook in XLSX format to the specified folder, and disposes the workbook resources.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate command‑line arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: GanttChartSaver <inputWorkbookPath> <outputFolderPath>");
                return;
            }

            string inputPath = args[0];
            string outputFolder = args[1];

            // Verify the input workbook exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file not found at '{inputPath}'.");
                return;
            }

            // Ensure the output folder exists (or create it)
            try
            {
                Directory.CreateDirectory(outputFolder);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: Unable to create or access output folder '{outputFolder}'. {ex.Message}");
                return;
            }

            Workbook workbook = null;
            try
            {
                // Load the workbook from the specified file
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook loaded successfully from '{inputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: Failed to load workbook. {ex.Message}");
                return;
            }

            // Check for at least one chart in the workbook (Aspose.Cells does not have a Gantt chart type)
            bool chartFound = false;
            try
            {
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    foreach (Chart chart in sheet.Charts)
                    {
                        // Any chart presence is considered; specific Gantt type is not supported
                        chartFound = true;
                        Console.WriteLine($"Chart found in worksheet '{sheet.Name}', name '{chart.Name}'.");
                        break;
                    }
                    if (chartFound) break;
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Warning: Unable to inspect charts. {ex.Message}");
            }

            if (!chartFound)
            {
                Console.WriteLine("Warning: No chart detected in the workbook. The file will still be saved.");
            }

            // Build the output file path
            string inputFileName = Path.GetFileNameWithoutExtension(inputPath);
            string outputPath = Path.Combine(outputFolder, $"{inputFileName}_GanttCopy.xlsx");

            // Save the workbook as XLSX
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: Failed to save workbook. {ex.Message}");
            }
            finally
            {
                // Release resources
                workbook?.Dispose();
            }
        }
    }
}
