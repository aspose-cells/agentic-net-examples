// Title: C# example: remove write protection from an Excel workbook and save it unprotected using Aspose.Cells
// Common Searches: C# code to remove write protection from an Excel workbook with Aspose.Cells | How to unprotect a password‑protected Excel file using Aspose.Cells .NET | Remove shared workbook protection without knowing the password in C# | Aspose.Cells example for unprotecting and saving an Excel workbook | Save an Excel file after removing its protection with Aspose.Cells
// Tags: Aspose.Cells workbook unprotect method | remove Excel write protection C# | save unprotected Excel file Aspose.Cells | load and save Excel without password .NET | prompt for workbook password Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace RemoveWriteProtection
{
    // The program validates command‑line arguments, loads the specified Excel workbook with Aspose.Cells, attempts to remove write protection using an empty password, falls back to prompting the user for a password if needed, and then saves the workbook (overwriting the original or to a new path) without any protection.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate command‑line arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Error: No input file specified.");
                Console.WriteLine("Usage: RemoveWriteProtection.exe <inputWorkbookPath> [outputWorkbookPath]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length > 1 ? args[1] : inputPath;

            // Ensure the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file not found: {inputPath}");
                return;
            }

            try
            {
                // Load the workbook (supports all Excel formats)
                Workbook workbook = new Workbook(inputPath);

                // Attempt to remove workbook protection
                bool protectionRemoved = false;
                try
                {
                    // Try unprotecting with an empty password
                    workbook.Unprotect(string.Empty);
                    protectionRemoved = true;
                    Console.WriteLine("Protection removed using empty password.");
                }
                catch (Exception exEmpty)
                {
                    Console.WriteLine("Empty password failed: " + exEmpty.Message);
                    Console.Write("Enter workbook password (or press Enter to abort): ");
                    string pwd = Console.ReadLine();

                    if (string.IsNullOrEmpty(pwd))
                    {
                        Console.WriteLine("No password provided. Cannot remove protection.");
                        return;
                    }

                    try
                    {
                        workbook.Unprotect(pwd);
                        protectionRemoved = true;
                        Console.WriteLine("Protection removed using supplied password.");
                    }
                    catch (Exception exPwd)
                    {
                        Console.WriteLine("Failed to unprotect workbook with supplied password: " + exPwd.Message);
                        return;
                    }
                }

                if (!protectionRemoved)
                {
                    Console.WriteLine("Workbook was not protected or could not be unprotected.");
                }

                // Save the workbook (overwrites original if outputPath equals inputPath)
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved without protection to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
