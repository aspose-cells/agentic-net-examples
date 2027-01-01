// Title: How to batch set the StandardWidth for all worksheets in an Excel workbook with Aspose.Cells for .NET
// Common Searches: C# command‑line tool to set the same column width for every sheet in an Excel file using Aspose.Cells | Aspose.Cells .NET code to apply a uniform StandardWidth to multiple worksheets | Set default column width for all worksheets in a workbook programmatically with Aspose.Cells | Batch update column width across all sheets in an Excel workbook via C# | How to change worksheet.Cells.StandardWidth for each sheet in a workbook using Aspose.Cells
// Tags: set worksheet StandardWidth Aspose.Cells | batch column width adjustment Excel | command‑line Excel column width C# | uniform default column width workbook | process multiple worksheets Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// A C# console application that takes an input Excel file, an output path, and an optional width value, loads the workbook with Aspose.Cells, iterates through every worksheet, sets each sheet's Cells.StandardWidth to the specified value (default 12.0), creates the output directory if needed, and saves the modified workbook while handling missing files and invalid arguments.
class Program
{
    /// <param name="args">
    /// args[0] - Path to the input Excel file (required)
    /// args[1] - Path to the output Excel file (required)
    /// args[2] - Desired StandardWidth value (optional, default = 12.0)
    /// </param>
    static void Main(string[] args)
    {
        if (args.Length < 2)
        {
            Console.WriteLine("Usage: Program.exe <inputFilePath> <outputFilePath> [standardWidth]");
            Console.WriteLine("  <inputFilePath>  : Path to the source workbook (e.g., input.xlsx)");
            Console.WriteLine("  <outputFilePath> : Path where the modified workbook will be saved (e.g., output.xlsx)");
            Console.WriteLine("  [standardWidth]  : Desired column width in character units (optional, default = 12.0)");
            return;
        }

        string inputPath = args[0];
        string outputPath = args[1];
        double standardWidth = 12.0; // default width

        if (args.Length >= 3)
        {
            if (!double.TryParse(args[2], out standardWidth) || standardWidth <= 0)
            {
                Console.WriteLine($"Invalid StandardWidth value '{args[2]}'. It must be a positive number.");
                return;
            }
        }

        // Verify that the input file exists before attempting to load it.
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Input file not found: {inputPath}");
            return;
        }

        try
        {
            // Load the workbook from the specified file.
            Workbook workbook = new Workbook(inputPath);
            Console.WriteLine($"Loaded workbook '{inputPath}'. Worksheets count: {workbook.Worksheets.Count}");

            // Apply the StandardWidth to each worksheet via its Cells collection.
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Cells.StandardWidth sets the default column width for the worksheet.
                sheet.Cells.StandardWidth = standardWidth;
                Console.WriteLine($"Worksheet '{sheet.Name}' - StandardWidth set to {standardWidth}");
            }

            // Ensure the output directory exists.
            string outputDir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the modified workbook.
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            // Report any unexpected errors.
            Console.WriteLine("An error occurred while processing the workbook:");
            Console.WriteLine(ex.GetType().FullName);
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}
