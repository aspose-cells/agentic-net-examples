// Title: C# program to remove workbook password protection with Aspose.Cells and save the unprotected Excel file
// Common Searches: how to unprotect an Excel workbook using Aspose.Cells in C# | remove workbook password and save as new file with Aspose.Cells .NET | C# code sample for loading a password‑protected Excel file and saving it without protection | Aspose.Cells command line tool to strip password from .xlsx | unprotect Excel workbook with supplied password and export to different location using Aspose.Cells
// Tags: Aspose.Cells workbook unprotect C# | remove Excel workbook password programmatically | save unprotected .xlsx with Aspose.Cells | load protected workbook using Aspose.Cells | command line password removal Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace RemoveWorkbookPassword
{
    // A console application that accepts an input Excel file, its password, and an output path. It verifies the file exists, loads the workbook with Aspose.Cells, checks for workbook protection, removes the password using Workbook.Unprotect, and saves the unprotected workbook to the specified location, handling errors gracefully.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 3)
            {
                Console.WriteLine("Usage: RemoveWorkbookPassword.exe <inputFile> <password> <outputFile>");
                return;
            }

            string inputFile = args[0];
            string password = args[1];
            string outputFile = args[2];

            // Verify input file existence
            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Error: Input file not found -> {inputFile}");
                return;
            }

            try
            {
                // Load the workbook (no need for LoadOptions because we are dealing with workbook protection,
                // not file encryption)
                Workbook workbook = new Workbook(inputFile);

                // Check if the workbook is actually protected with a password
                if (workbook.IsWorkbookProtectedWithPassword)
                {
                    // Attempt to unprotect using the supplied password
                    workbook.Unprotect(password);
                    Console.WriteLine("Workbook password removed successfully.");
                }
                else
                {
                    Console.WriteLine("Warning: The workbook is not protected with a password.");
                }

                // Save the unprotected workbook to the specified location.
                // Aspose.Cells infers the format from the file extension.
                workbook.Save(outputFile);
                Console.WriteLine($"Unprotected workbook saved to: {outputFile}");
            }
            catch (Exception ex)
            {
                // Output any exception details for troubleshooting
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
