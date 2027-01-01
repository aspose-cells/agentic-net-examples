// Title: Unprotect an Excel workbook’s structure with a password and save the result using Aspose.Cells for .NET
// Common Searches: C# code to remove workbook structure protection with a password using Aspose.Cells | How to load a password‑protected .xlsx and save it unprotected with Aspose.Cells .NET | Aspose.Cells unprotect workbook example with custom input and output paths | Programmatically disable Excel workbook protection in C# and export the file | Unprotect protected.xlsx and create unprotected.xlsx using Aspose.Cells library
// Tags: Aspose.Cells workbook unprotect password | C# remove Excel workbook structure protection | save unprotected workbook Aspose.Cells | load protected .xlsx with password Aspose.Cells | Workbook.Unprotect method usage

using System;
using System.IO;
using Aspose.Cells;

namespace UnprotectWorkbookDemo
{
    // The sample loads a password‑protected Excel file, checks its protection status, calls Workbook.Unprotect with the supplied password to remove the workbook structure protection, verifies the change, and then saves the unprotected workbook to a new file, handling missing files and errors gracefully.
    class Program
    {
        /// <param name="args">
        /// Optional command‑line arguments:
        ///   args[0] - path to the protected workbook (default: "protected.xlsx")
        ///   args[1] - password used to protect the workbook (default: "myPassword")
        ///   args[2] - path for the unprotected output workbook (default: "unprotected.xlsx")
        /// </param>
        static void Main(string[] args)
        {
            // Determine file paths and password, falling back to defaults if not supplied.
            string inputPath = args.Length > 0 ? args[0] : "protected.xlsx";
            string password = args.Length > 1 ? args[1] : "myPassword";
            string outputPath = args.Length > 2 ? args[2] : "unprotected.xlsx";

            // Validate the input file.
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: The input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the protected workbook.
                Workbook workbook = new Workbook(inputPath);

                // Display current workbook protection status (structure/window).
                Console.WriteLine($"Workbook protection status before unprotect: {workbook.Settings.IsProtected}");

                // Unprotect the workbook structure using the supplied password.
                workbook.Unprotect(password);

                // Verify that the workbook is now unprotected.
                Console.WriteLine($"Workbook protection status after unprotect: {workbook.Settings.IsProtected}");

                // Save the unprotected workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Unprotected workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Report any errors (e.g., wrong password, corrupted file).
                Console.Error.WriteLine($"An error occurred while unprotecting the workbook: {ex.Message}");
            }
        }
    }
}
