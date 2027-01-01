// Title: How to export every worksheet in an Excel workbook as individual HTML files using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells export each worksheet to its own HTML file | Save Excel sheets as separate HTML pages with Aspose.Cells .NET | Generate individual HTML files for all worksheets in a workbook using Aspose.Cells | Aspose.Cells HtmlSaveOptions export active worksheet only while looping through sheets | Create file‑system safe filenames from worksheet names in Aspose.Cells
// Tags: Aspose.Cells HtmlSaveOptions ExportActiveWorksheetOnly | Aspose.Cells per‑worksheet HTML export .NET | C# generate safe file names for worksheet titles | Aspose.Cells export hidden worksheets to HTML | Aspose.Cells workbook iteration save each sheet as HTML

using System;
using System.IO;
using Aspose.Cells;

// The C# program validates input, loads an Excel workbook with Aspose.Cells, configures HtmlSaveOptions to export only the active worksheet (including hidden ones) while preserving gridlines, iterates through all worksheets, activates each sheet, creates a file‑system‑safe name, and saves each worksheet as a separate HTML file in a specified output directory.
class Program
{
    static void Main(string[] args)
    {
        try
        {
            // Validate arguments
            if (args.Length < 1)
            {
                Console.WriteLine("Error: Missing input workbook path.");
                Console.WriteLine("Usage: Program.exe <inputWorkbookPath> [outputDirectory]");
                return;
            }

            string inputPath = args[0];
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                return;
            }

            // Determine output directory
            string outputDir = args.Length >= 2 ? args[1] : Path.Combine(Path.GetDirectoryName(inputPath) ?? ".", "HtmlSheets");
            Directory.CreateDirectory(outputDir);

            // Load the workbook
            Workbook workbook = new Workbook(inputPath);
            Console.WriteLine($"Loaded workbook \"{Path.GetFileName(inputPath)}\" with {workbook.Worksheets.Count} worksheet(s).");

            // Configure HTML save options to export only the active worksheet
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions
            {
                ExportActiveWorksheetOnly = true,
                // Optional: keep gridlines, set other preferences as needed
                ExportGridLines = true,
                // Ensure that hidden worksheets are also exported when they become active
                ExportHiddenWorksheet = true
            };

            // Iterate through each worksheet and save it as a separate HTML file
            for (int i = 0; i < workbook.Worksheets.Count; i++)
            {
                // Activate the current worksheet
                workbook.Worksheets.ActiveSheetIndex = i;
                Worksheet sheet = workbook.Worksheets[i];
                string safeSheetName = MakeFileNameSafe(sheet.Name);
                string outputPath = Path.Combine(outputDir, $"{safeSheetName}.html");

                // Save the active worksheet as HTML
                workbook.Save(outputPath, htmlOptions);
                Console.WriteLine($"Saved worksheet \"{sheet.Name}\" to \"{outputPath}\".");
            }

            Console.WriteLine("All worksheets have been exported successfully.");
        }
        catch (Exception ex)
        {
            // Report any unexpected errors
            Console.WriteLine("An unexpected error occurred:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }

    /// <summary>
    /// Replaces invalid filename characters with an underscore.
    /// </summary>
    private static string MakeFileNameSafe(string name)
    {
        foreach (char c in Path.GetInvalidFileNameChars())
        {
            name = name.Replace(c, '_');
        }
        return name;
    }
}
