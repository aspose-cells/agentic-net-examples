// Title: How to load only the "Summary" and "Data" worksheets from an Excel file using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# load workbook with only selected sheets by name | filter Excel workbook to keep only Summary and Data worksheets using Aspose.Cells | remove unwanted worksheets after loading an .xlsx file with Aspose.Cells in C# | C# code to load specific worksheets from an Excel file with Aspose.Cells | Aspose.Cells load specific worksheets without loading the entire workbook
// Tags: load selected worksheets Aspose.Cells C# | filter workbook by sheet name Aspose.Cells | remove non‑matching worksheets Aspose.Cells | save filtered workbook as Xlsx Aspose.Cells | case‑insensitive worksheet name comparison C#

using System;
using System.IO;
using Aspose.Cells;

namespace LoadSpecificWorksheets
{
    // The example validates command‑line arguments, loads the full workbook with Aspose.Cells, iterates through the worksheets in reverse order, and removes any sheet whose name is not "Summary" or "Data" (case‑insensitive). It then lists the retained worksheet names and saves the filtered workbook to the specified output path as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate command‑line arguments
            if (args.Length < 1)
            {
                Console.WriteLine("Usage: LoadSpecificWorksheets <inputFilePath> [outputFilePath]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length >= 2 ? args[1] : "FilteredWorkbook.xlsx";

            // Ensure the input file exists before attempting to load it
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file not found – \"{inputPath}\"");
                return;
            }

            try
            {
                // Load the workbook without any filter (the API version does not support worksheet name filtering directly)
                Workbook workbook = new Workbook(inputPath);

                // Keep only the worksheets named "Summary" or "Data"
                for (int i = workbook.Worksheets.Count - 1; i >= 0; i--)
                {
                    string sheetName = workbook.Worksheets[i].Name;
                    if (!string.Equals(sheetName, "Summary", StringComparison.OrdinalIgnoreCase) &&
                        !string.Equals(sheetName, "Data", StringComparison.OrdinalIgnoreCase))
                    {
                        workbook.Worksheets.RemoveAt(i);
                    }
                }

                // List the worksheets that remain loaded
                Console.WriteLine("Worksheets loaded into the workbook:");
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    Console.WriteLine($"- {ws.Name}");
                }

                // Save the filtered workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Filtered workbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                // Output full exception details – do not hide failures
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.ToString());
            }
        }
    }
}
