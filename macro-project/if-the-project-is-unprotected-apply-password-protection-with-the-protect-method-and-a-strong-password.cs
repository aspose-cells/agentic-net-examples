// Title: Protect an unprotected Excel workbook with a strong password using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells protect workbook with password only if not already protected | How to add strong password protection to an existing .xlsx file using Aspose.Cells | Check workbook.IsWorkbookProtectedWithPassword before applying ProtectionType.All in C# | Save a password‑protected Excel file to a new path with Aspose.Cells SaveFormat.Xlsx | Command‑line tool to protect Excel files using Aspose.Cells in .NET
// Tags: Aspose.Cells Workbook.Protect strong password | C# detect existing workbook password protection | Protect Excel workbook structure and windows | Save protected workbook as Xlsx with Aspose.Cells | Command line Excel password protection .NET

using System;
using System.IO;
using Aspose.Cells;

// Loads an .xlsx file, checks workbook.IsWorkbookProtectedWithPassword, applies Workbook.Protect(ProtectionType.All, strongPassword) when unprotected, and saves the protected workbook to a new file using SaveFormat.Xlsx.
class Program
{
    static void Main(string[] args)
    {
        // Validate arguments
        if (args.Length < 1)
        {
            Console.WriteLine("Usage: Program.exe <input.xlsx> [output.xlsx]");
            return;
        }

        string inputPath = args[0];
        string outputPath = args.Length > 1
            ? args[1]
            : Path.Combine(
                Path.GetDirectoryName(inputPath) ?? string.Empty,
                Path.GetFileNameWithoutExtension(inputPath) + "_protected" + Path.GetExtension(inputPath));

        // Verify input file exists
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook from the specified file
            Workbook workbook = new Workbook(inputPath);

            // Check if the workbook is already protected with a password
            if (workbook.IsWorkbookProtectedWithPassword)
            {
                Console.WriteLine("The workbook is already password protected. No changes were made.");
            }
            else
            {
                // Define a strong password
                const string strongPassword = "Str0ngP@ssw0rd!2026";

                // Apply protection to the entire workbook (structure + windows) with the strong password
                workbook.Protect(ProtectionType.All, strongPassword);
                Console.WriteLine("Password protection applied to the workbook.");

                // Save the protected workbook to the output path
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Protected workbook saved to \"{outputPath}\".");
            }

            // Clean up resources
            workbook.Dispose();
        }
        catch (Exception ex)
        {
            // Report any unexpected errors
            Console.WriteLine("An error occurred while processing the workbook:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}
