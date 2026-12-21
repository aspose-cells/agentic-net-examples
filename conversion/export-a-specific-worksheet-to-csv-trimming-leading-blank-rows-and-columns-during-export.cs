// Title: Export a specific worksheet to CSV with trimmed leading blank rows and columns using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells export single sheet to CSV while removing leading empty rows and columns | How to save a worksheet by name or index as CSV with TxtSaveOptions trimming blanks | Export only the active worksheet to CSV in .NET using Aspose.Cells | Trim leading blank rows and columns when converting Excel to CSV with Aspose.Cells | Aspose.Cells CSV export of selected sheet with ExportAllSheets set to false
// Tags: export specific worksheet to csv Aspose.Cells | trim leading blank rows columns TxtSaveOptions | select worksheet by index or name Aspose.Cells | export active sheet only csv saveoptions | c# .net excel to csv conversion Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace ExportWorksheetToCsv
{
    // The example loads an Excel workbook, selects a worksheet by index or name (or uses the active sheet), and saves it as a CSV file. TxtSaveOptions are configured to export only the chosen sheet, use a comma separator, UTF‑8 encoding, and trim any leading blank rows and columns.
    class Program
    {
        /// <param name="args">
        /// args[0] - Input Excel file path (required)
        /// args[1] - Output CSV file path (required)
        /// args[2] - Worksheet identifier (optional): either zero‑based index or sheet name
        /// </param>
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args.Length < 2)
                {
                    Console.WriteLine("Usage: ExportWorksheetToCsv <input.xlsx> <output.csv> [sheetIndexOrName]");
                    return;
                }

                string inputPath = args[0];
                string outputPath = args[1];
                string sheetIdentifier = args.Length >= 3 ? args[2] : null;

                // Verify input file exists
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Determine the worksheet to export
                Worksheet targetSheet = null;
                if (!string.IsNullOrEmpty(sheetIdentifier))
                {
                    // Try to parse as integer index first
                    if (int.TryParse(sheetIdentifier, out int sheetIndex))
                    {
                        if (sheetIndex < 0 || sheetIndex >= workbook.Worksheets.Count)
                        {
                            Console.WriteLine($"Error: Sheet index {sheetIndex} is out of range. Workbook contains {workbook.Worksheets.Count} sheet(s).");
                            return;
                        }
                        targetSheet = workbook.Worksheets[sheetIndex];
                    }
                    else
                    {
                        // Treat as sheet name
                        targetSheet = workbook.Worksheets[sheetIdentifier];
                        if (targetSheet == null)
                        {
                            Console.WriteLine($"Error: No worksheet named \"{sheetIdentifier}\" found in the workbook.");
                            return;
                        }
                    }
                }
                else
                {
                    // No identifier supplied – use the active sheet (first sheet by default)
                    targetSheet = workbook.Worksheets[workbook.Worksheets.ActiveSheetIndex];
                }

                // Activate the selected worksheet (required when ExportAllSheets = false)
                workbook.Worksheets.ActiveSheetIndex = targetSheet.Index;

                // Configure TxtSaveOptions for CSV export
                TxtSaveOptions saveOptions = new TxtSaveOptions(SaveFormat.Csv)
                {
                    // Trim leading blank rows and columns (default is true, set explicitly for clarity)
                    TrimLeadingBlankRowAndColumn = true,

                    // Optional: you can control other aspects such as separator, encoding, etc.
                    Separator = ',',                     // comma for CSV
                    Encoding = System.Text.Encoding.UTF8,

                    // Export only the active sheet
                    ExportAllSheets = false
                };

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the selected worksheet as CSV
                workbook.Save(outputPath, saveOptions);

                Console.WriteLine($"Worksheet \"{targetSheet.Name}\" (index {targetSheet.Index}) exported successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
