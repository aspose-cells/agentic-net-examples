// Title: C# example: protect each worksheet with a unique password derived from the workbook filename using Aspose.Cells
// Common Searches: C# Aspose.Cells protect each worksheet with a different password based on file name | How to set individual worksheet passwords programmatically in Aspose.Cells .NET | Generate worksheet protection password from Excel file name using Aspose.Cells | Save workbook with per‑sheet passwords using Aspose.Cells for .NET | Protect all sheets in an Excel file with unique passwords in C#
// Tags: Aspose.Cells worksheet protection per sheet | C# generate worksheet password from filename | Aspose.Cells Protect method with ProtectionType.All | save protected workbook as xlsx Aspose.Cells | dynamic per‑sheet password Aspose.Cells .NET

using System;
using System.IO;
using Aspose.Cells;

namespace WorksheetProtectionDemo
{
    // The sample loads an Excel workbook, derives a base password from the input file name, iterates through each worksheet, creates a unique password by appending the sheet name, applies full protection with sheet.Protect(ProtectionType.All, password, null), and saves the protected workbook as a new .xlsx file.
    class Program
    {
        /// <param name="args">
        /// args[0] - Path to the input Excel file (required).
        /// args[1] - Path to the output Excel file (optional). If omitted, a file named "<original>_protected.xlsx" will be created next to the input file.
        /// </param>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 1)
            {
                Console.WriteLine("Usage: WorksheetProtectionDemo.exe <input.xlsx> [output.xlsx]");
                return;
            }

            string inputPath = args[0];
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file not found: {inputPath}");
                return;
            }

            // Determine output path
            string outputPath;
            if (args.Length >= 2)
            {
                outputPath = args[1];
            }
            else
            {
                string directory = Path.GetDirectoryName(inputPath) ?? Directory.GetCurrentDirectory();
                string baseName = Path.GetFileNameWithoutExtension(inputPath);
                outputPath = Path.Combine(directory, $"{baseName}_protected.xlsx");
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Base part of the password derived from the input file name (without extension)
                string fileBaseName = Path.GetFileNameWithoutExtension(inputPath);

                // Protect each worksheet individually
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Create a unique password for the worksheet
                    // Example: "Report_SalesData" where "Report" is the file base name and "SalesData" is the worksheet name
                    string password = $"{fileBaseName}_{sheet.Name}";

                    // Protect the worksheet with all protection types using the generated password
                    // The third parameter (oldPassword) is null because the sheet is not previously protected
                    sheet.Protect(ProtectionType.All, password, null);

                    Console.WriteLine($"Worksheet '{sheet.Name}' protected with password '{password}'.");
                }

                // Save the protected workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Protected workbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                // Report any errors without suppressing them
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
