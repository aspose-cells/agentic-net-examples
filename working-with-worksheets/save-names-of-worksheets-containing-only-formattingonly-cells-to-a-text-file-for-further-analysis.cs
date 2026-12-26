using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace FormattingOnlySheetsExtractor
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// Expected arguments:
        ///   1. Path to the source Excel workbook (e.g., "input.xlsx")
        ///   2. Path to the destination text file (e.g., "FormattingOnlySheets.txt")
        /// </summary>
        /// <param name="args">Command‑line arguments.</param>
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args.Length != 2)
                {
                    Console.WriteLine("Usage: FormattingOnlySheetsExtractor <inputWorkbookPath> <outputTextFilePath>");
                    return;
                }

                string inputPath = args[0];
                string outputPath = args[1];

                // Verify input file existence
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                    return;
                }

                // Optional: Apply Aspose.Cells license if a license file is present
                ApplyLicenseIfExists();

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Collect names of worksheets that contain only formatting (no data)
                List<string> formattingOnlySheets = new List<string>();

                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Cells.MaxDataRow / MaxDataColumn return -1 when there is no cell containing data.
                    // This includes worksheets that are completely empty or contain only formatting.
                    if (sheet.Cells.MaxDataRow == -1 && sheet.Cells.MaxDataColumn == -1)
                    {
                        formattingOnlySheets.Add(sheet.Name);
                    }
                }

                // Write results to the output text file
                if (formattingOnlySheets.Count == 0)
                {
                    Console.WriteLine("No worksheets with formatting‑only cells were found.");
                    // Still create an empty file to indicate the operation completed.
                    File.WriteAllText(outputPath, string.Empty);
                }
                else
                {
                    File.WriteAllLines(outputPath, formattingOnlySheets);
                    Console.WriteLine($"Found {formattingOnlySheets.Count} worksheet(s) with formatting‑only cells.");
                    Console.WriteLine($"Worksheet names have been saved to \"{outputPath}\".");
                }
            }
            catch (Exception ex)
            {
                // Unexpected errors are reported to the console.
                Console.WriteLine($"An unexpected error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Attempts to load an Aspose.Cells license from "Aspose.Cells.lic" located in the same directory as the executable.
        /// If the license file is missing or invalid, the method silently continues, allowing the library to operate in evaluation mode.
        /// </summary>
        private static void ApplyLicenseIfExists()
        {
            try
            {
                string exeDirectory = AppDomain.CurrentDomain.BaseDirectory;
                string licensePath = Path.Combine(exeDirectory, "Aspose.Cells.lic");

                if (File.Exists(licensePath))
                {
                    License license = new License();
                    license.SetLicense(licensePath);
                    Console.WriteLine("Aspose.Cells license applied successfully.");
                }
                else
                {
                    Console.WriteLine("License file not found. Running in evaluation mode.");
                }
            }
            catch (Exception licEx)
            {
                Console.WriteLine($"Failed to apply license: {licEx.Message}");
                // Continue without license; evaluation mode will be used.
            }
        }
    }
}