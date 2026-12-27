using System;
using System.IO;
using Aspose.Cells;

class Program
{
    /// <summary>
    /// Loads an XLSX workbook from the specified file path while excluding all embedded charts.
    /// </summary>
    /// <param name="args">
    /// args[0] – full path to the source XLSX file.
    /// args[1] – (optional) full path where the workbook will be saved after loading (useful for verification).
    /// </param>
    static void Main(string[] args)
    {
        if (args == null || args.Length == 0)
        {
            Console.WriteLine("Usage: Program.exe <sourceXlsxPath> [<outputXlsxPath>]");
            return;
        }

        string sourcePath = args[0];
        string outputPath = args.Length > 1 ? args[1] : null;

        try
        {
            // Verify that the source file exists
            if (!File.Exists(sourcePath))
            {
                Console.WriteLine($"Error: The file \"{sourcePath}\" does not exist.");
                return;
            }

            // Load the workbook (all content is loaded)
            Workbook workbook = new Workbook(sourcePath);

            // Remove all charts from each worksheet
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                sheet.Charts.Clear();
            }

            Console.WriteLine($"Workbook \"{sourcePath}\" loaded successfully with charts excluded.");

            // Optional: save the workbook to verify that charts are indeed missing.
            if (!string.IsNullOrWhiteSpace(outputPath))
            {
                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved (charts excluded) to \"{outputPath}\".");
            }
        }
        catch (Exception ex)
        {
            // Report any unexpected errors
            Console.WriteLine("An error occurred while processing the workbook:");
            Console.WriteLine(ex.ToString());
        }
    }
}