// Title: How to load an .sxc workbook, rename its active worksheet, and save it as a CSV file using Aspose.Cells for .NET
// Common Searches: C# load .sxc file with Aspose.Cells and rename active sheet before CSV export | Aspose.Cells .NET change worksheet name uniquely then convert to CSV | Programmatically rename active worksheet in an OpenOffice Calc workbook and save as CSV using Aspose.Cells | Convert SXC spreadsheet to CSV after renaming the active worksheet in C# | Aspose.Cells example for loading SXC, renaming sheet, and exporting active sheet to CSV
// Tags: load sxc workbook Aspose.Cells .NET | rename active worksheet Aspose.Cells | export worksheet to csv Aspose.Cells | unique worksheet name handling C# | save format csv Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsSxcToCsv
{
    // The example loads an OpenOffice Calc (.sxc) workbook with Aspose.Cells, retrieves the active worksheet, renames it while ensuring the name is unique, keeps the sheet active, and then saves that worksheet as a CSV file, with path validation and exception handling.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths.
            // If command‑line arguments are provided, use them; otherwise fall back to default names.
            string inputPath = args.Length > 0 ? args[0] : "input.sxc";
            string outputPath = args.Length > 1 ? args[1] : "output.csv";

            // Validate that the input file exists.
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the SXC workbook. Aspose.Cells automatically detects the format from the extension.
                Workbook workbook = new Workbook(inputPath);

                // Get the currently active worksheet.
                int activeIndex = workbook.Worksheets.ActiveSheetIndex;
                Worksheet activeSheet = workbook.Worksheets[activeIndex];

                // Rename the active worksheet.
                string newSheetName = "RenamedSheet";
                // Ensure the new name is unique within the workbook.
                if (workbook.Worksheets.Any(ws => ws.Name.Equals(newSheetName, StringComparison.OrdinalIgnoreCase)))
                {
                    Console.Error.WriteLine($"Warning: A worksheet named \"{newSheetName}\" already exists. Appending a suffix.");
                    int suffix = 1;
                    while (workbook.Worksheets.Any(ws => ws.Name.Equals($"{newSheetName}_{suffix}", StringComparison.OrdinalIgnoreCase)))
                    {
                        suffix++;
                    }
                    newSheetName = $"{newSheetName}_{suffix}";
                }
                activeSheet.Name = newSheetName;
                Console.WriteLine($"Active worksheet renamed to \"{newSheetName}\".");

                // When saving to CSV, Aspose.Cells writes the currently active sheet.
                // Ensure the sheet we just renamed remains the active one.
                workbook.Worksheets.ActiveSheetIndex = activeIndex;

                // Save the active worksheet as CSV.
                workbook.Save(outputPath, SaveFormat.Csv);
                Console.WriteLine($"Worksheet exported successfully to CSV file \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Catch any unexpected exceptions and report them.
                Console.Error.WriteLine($"An error occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
