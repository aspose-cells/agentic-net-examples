// Title: Export all charts from a folder of XLSX workbooks to PNG images with Spanish (es-ES) culture using Aspose.Cells in C#
// Common Searches: C# code to batch convert Excel chart objects to PNG files with Aspose.Cells and set workbook culture to es-ES | How to iterate through worksheets and charts in multiple .xlsx files and save each chart as an image using Aspose.Cells | Export charts from Excel files in a directory to PNG while applying Spanish locale in Aspose.Cells | Aspose.Cells render chart to PNG for each workbook in a folder with specific CultureInfo | Batch process XLSX files to extract charts as PNG images in .NET
// Tags: batch export charts to PNG using Aspose.Cells | Spanish es-ES CultureInfo workbook setting Aspose.Cells | enumerate worksheets and chart objects C# | chart rendering to image Aspose.Cells API | automated processing of multiple XLSX files

using System;
using System.Globalization;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

// The C# program scans a specified input directory for .xlsx files, loads each workbook with Aspose.Cells, applies the Spanish (es-ES) CultureInfo, iterates through every worksheet and its charts, and saves each chart as a uniquely named PNG file in an output folder. It handles missing files and rendering errors, logging progress to the console.
class Program
{
    static void Main(string[] args)
    {
        // Determine input and output folders (can be passed as command‑line arguments)
        string inputFolder = args.Length > 0 ? args[0] : "InputXlsx";
        string outputFolder = args.Length > 1 ? args[1] : "OutputCharts";

        if (!Directory.Exists(inputFolder))
        {
            Console.Error.WriteLine($"Input folder does not exist: {inputFolder}");
            return;
        }

        Directory.CreateDirectory(outputFolder);

        string[] xlsxFiles = Directory.GetFiles(inputFolder, "*.xlsx", SearchOption.TopDirectoryOnly);
        if (xlsxFiles.Length == 0)
        {
            Console.WriteLine($"No XLSX files found in folder: {inputFolder}");
            return;
        }

        foreach (string filePath in xlsxFiles)
        {
            try
            {
                if (!File.Exists(filePath))
                {
                    Console.Error.WriteLine($"File not found: {filePath}");
                    continue;
                }

                Console.WriteLine($"Processing file: {Path.GetFileName(filePath)}");

                // Load workbook with default options
                Workbook workbook = new Workbook(filePath);

                // Apply Spanish culture (es‑ES) to the workbook settings
                workbook.Settings.CultureInfo = new CultureInfo("es-ES");

                // Prepare image options (default format is PNG)
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions();

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    int chartCounter = 0;

                    // Iterate through all charts on the current worksheet
                    foreach (Chart chart in sheet.Charts)
                    {
                        try
                        {
                            // Build a unique file name for each chart
                            string chartFileName = $"{Path.GetFileNameWithoutExtension(filePath)}_Sheet{sheet.Index}_Chart{chartCounter}.png";
                            string chartFilePath = Path.Combine(outputFolder, chartFileName);

                            // Render and save the chart directly to a PNG file
                            chart.ToImage(chartFilePath, imgOptions);
                            Console.WriteLine($"  Saved chart to: {chartFileName}");
                        }
                        catch (Exception exChart)
                        {
                            Console.Error.WriteLine($"  Error saving chart #{chartCounter} on sheet {sheet.Index}: {exChart.Message}");
                        }

                        chartCounter++;
                    }
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error processing file '{filePath}': {ex.Message}");
            }
        }

        Console.WriteLine("Batch processing completed.");
    }
}
