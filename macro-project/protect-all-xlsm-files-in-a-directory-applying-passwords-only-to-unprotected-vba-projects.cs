// Title: Batch protect VBA projects in XLSM workbooks with Aspose.Cells for .NET (C#)
// Common Searches: C# how to add a password to VBA projects in multiple .xlsm files using Aspose.Cells | Aspose.Cells protect unprotected VBA macros in a folder of macro-enabled workbooks | batch apply VBA project password to all XLSM files in a directory with .NET | iterate through XLSM files and set VBA password programmatically using Aspose.Cells | skip already protected VBA projects when batch protecting Excel macro files in C#
// Tags: batch VBA project protection Aspose.Cells | protect VBA project in XLSM C# | Aspose.Cells VbaProject.Protect usage | iterate over macro-enabled workbooks programmatically | skip already protected VBA projects Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

// The C# program scans a given folder for *.xlsm files, opens each workbook with Aspose.Cells, checks for an unprotected VBA project, applies a password via VbaProject.Protect, and saves the workbook, skipping files without VBA projects or those already protected.
class Program
{
    // Password to apply to unprotected VBA projects
    private const string VbaPassword = "Password123";

    static void Main(string[] args)
    {
        // Determine the target directory
        string targetDirectory = args.Length > 0 ? args[0] : Directory.GetCurrentDirectory();

        if (!Directory.Exists(targetDirectory))
        {
            Console.WriteLine($"Error: Directory \"{targetDirectory}\" does not exist.");
            return;
        }

        Console.WriteLine($"Processing XLSM files in: {targetDirectory}");
        string[] xlsmFiles = Directory.GetFiles(targetDirectory, "*.xlsm", SearchOption.TopDirectoryOnly);

        if (xlsmFiles.Length == 0)
        {
            Console.WriteLine("No XLSM files found.");
            return;
        }

        foreach (string filePath in xlsmFiles)
        {
            try
            {
                Console.WriteLine($"\nOpening file: {Path.GetFileName(filePath)}");
                Workbook workbook = new Workbook(filePath);

                // Access the VBA project (always present for macro-enabled workbooks)
                VbaProject vbaProject = workbook.VbaProject;

                // If there is no VBA project or it already has protection, skip it
                if (vbaProject == null)
                {
                    Console.WriteLine("  No VBA project found. Skipping.");
                    continue;
                }

                if (vbaProject.IsProtected)
                {
                    Console.WriteLine("  VBA project is already protected. Skipping.");
                    continue;
                }

                // Protect the VBA project (not locked for viewing, just password protection)
                vbaProject.Protect(false, VbaPassword);
                Console.WriteLine("  VBA project protected successfully.");

                // Save the workbook, overwriting the original file
                workbook.Save(filePath, SaveFormat.Xlsm);
                Console.WriteLine("  File saved.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"  Error processing file \"{Path.GetFileName(filePath)}\": {ex.Message}");
            }
        }

        Console.WriteLine("\nProcessing completed.");
    }
}
