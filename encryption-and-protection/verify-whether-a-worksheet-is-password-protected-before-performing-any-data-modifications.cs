// Title: Check if an Excel worksheet is password‑protected before modifying it using Aspose.Cells for .NET
// Common Searches: how to determine if an Excel worksheet is password protected with Aspose.Cells C# | Aspose.Cells C# detect worksheet protection before writing data | skip modifications on password‑protected sheet using Aspose.Cells .NET | C# code to test worksheet lock status with Aspose.Cells | unprotect Excel sheet with empty password Aspose.Cells exception handling
// Tags: detect worksheet password protection Aspose.Cells | unprotect worksheet with empty password .NET | conditional data update based on sheet protection | skip edits on protected Excel worksheet Aspose.Cells | C# worksheet lock status check Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace WorksheetProtectionCheck
{
    // The example loads an Excel workbook, attempts to unprotect the first worksheet with an empty password, and uses the resulting exception to determine if the sheet is password‑protected. If unprotected, it writes values, updates formulas, and saves the file; otherwise it skips any modifications.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (can be overridden via command‑line arguments)
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found.");
                return;
            }

            // Load the workbook
            Workbook workbook;
            try
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook \"{inputPath}\" loaded successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook \"{inputPath}\": {ex.Message}");
                return;
            }

            // Choose the worksheet to work with (first worksheet in this example)
            Worksheet sheet = workbook.Worksheets[0];
            Console.WriteLine($"Working with worksheet \"{sheet.Name}\".");

            // Determine if the worksheet is password protected
            bool isPasswordProtected = false;
            try
            {
                // Attempt to unprotect with an empty password.
                // If the worksheet is protected with a password, an exception will be thrown.
                sheet.Unprotect(string.Empty);
            }
            catch
            {
                // Exception indicates a password is required.
                isPasswordProtected = true;
            }

            if (isPasswordProtected)
            {
                Console.WriteLine("The worksheet is password protected. No modifications will be performed.");
            }
            else
            {
                Console.WriteLine("The worksheet is not password protected. Performing data modifications...");

                try
                {
                    // Example modification: write a value into cell A1
                    sheet.Cells["A1"].PutValue("Modified by Aspose.Cells");

                    // Additional modifications
                    sheet.Cells["B2"].PutValue(DateTime.Now);
                    sheet.Cells["C3"].Formula = "=SUM(B2:B10)";

                    // Re‑calculate formulas after changes
                    workbook.CalculateFormula();

                    Console.WriteLine("Modifications completed.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error during modifications: {ex.Message}");
                }
            }

            // Save the workbook (overwrites if the same file is used)
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}
