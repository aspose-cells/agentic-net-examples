using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Validate arguments
        if (args.Length == 0)
        {
            Console.WriteLine("Usage: Program.exe <inputWorkbookPath> [outputReportPath]");
            return;
        }

        string inputPath = args[0];
        string outputPath = args.Length > 1 ? args[1] : null;

        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);

            // Prepare a StringWriter to collect the report
            StringWriter reportWriter = new StringWriter();

            // Iterate through each worksheet
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                int customFormatCount = 0;

                // Enumerate all cells in the worksheet
                foreach (Cell cell in sheet.Cells)
                {
                    // Retrieve the style of the cell
                    Style style = cell.GetStyle();

                    // The Custom property returns an empty string if the format is built‑in.
                    // A non‑empty value indicates a custom number format.
                    if (!string.IsNullOrEmpty(style.Custom))
                    {
                        customFormatCount++;
                    }
                }

                string line = $"Worksheet \"{sheet.Name}\": {customFormatCount} cell(s) with custom number formats.";
                Console.WriteLine(line);
                reportWriter.WriteLine(line);
            }

            // If an output path was supplied, write the report to the file
            if (!string.IsNullOrEmpty(outputPath))
            {
                File.WriteAllText(outputPath, reportWriter.ToString());
                Console.WriteLine($"Report written to \"{outputPath}\".");
            }
        }
        catch (Exception ex)
        {
            // Output full exception details – do not hide failures
            Console.WriteLine("An error occurred while processing the workbook:");
            Console.WriteLine(ex.ToString());
        }
    }
}