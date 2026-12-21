// Title: Programmatically copy a master workbook’s theme to multiple Excel files with Aspose.Cells for .NET
// Common Searches: C# code to copy an Excel workbook theme to other workbooks using Aspose.Cells | How to batch apply a theme from a master .xlsx to many files in .NET | Aspose.Cells CopyTheme method example for processing a folder of workbooks | Apply master workbook theme to child workbooks without opening Excel | Automate Excel theme cloning across multiple files with Aspose.Cells C#
// Tags: copy workbook theme Aspose.Cells | apply master theme to child workbooks | automate Excel theme cloning C# | process folder of xlsx files Aspose.Cells | theme transfer between workbooks .NET

using System;
using System.IO;
using Aspose.Cells;

// The sample loads a master Excel workbook, scans a specified directory for .xlsx files, clones the master workbook's theme to each child workbook using the Workbook.CopyTheme method, and saves the updated files either to an output folder or overwrites the originals, with comprehensive error handling and resource cleanup.
class Program
{
    static void Main(string[] args)
    {
        // Expected arguments:
        // 1. Path to the master workbook (the workbook that contains the desired theme)
        // 2. Path to the folder that contains child workbooks (xlsx files) to which the theme will be applied
        // 3. (Optional) Path to the output folder where themed workbooks will be saved.
        //    If omitted, the original child files will be overwritten.
        if (args.Length < 2)
        {
            Console.WriteLine("Usage: Program <masterWorkbookPath> <childWorkbooksFolder> [outputFolder]");
            return;
        }

        string masterPath = args[0];
        string childFolder = args[1];
        string outputFolder = args.Length >= 3 ? args[2] : childFolder; // overwrite if not supplied

        // Validate master workbook path
        if (!File.Exists(masterPath))
        {
            Console.WriteLine($"Error: Master workbook not found at '{masterPath}'.");
            return;
        }

        // Validate child workbooks folder
        if (!Directory.Exists(childFolder))
        {
            Console.WriteLine($"Error: Child workbooks folder not found at '{childFolder}'.");
            return;
        }

        // Ensure output folder exists
        if (!Directory.Exists(outputFolder))
        {
            try
            {
                Directory.CreateDirectory(outputFolder);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: Unable to create output folder '{outputFolder}'. {ex.Message}");
                return;
            }
        }

        // Load the master workbook
        Workbook masterWorkbook;
        try
        {
            masterWorkbook = new Workbook(masterPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: Failed to load master workbook. {ex.Message}");
            return;
        }

        // Find all .xlsx files in the child folder (non‑recursive)
        string[] childFiles = Directory.GetFiles(childFolder, "*.xlsx");
        if (childFiles.Length == 0)
        {
            Console.WriteLine("Info: No .xlsx files found in the child workbooks folder.");
            masterWorkbook.Dispose();
            return;
        }

        foreach (string childPath in childFiles)
        {
            try
            {
                // Load child workbook
                Workbook childWorkbook = new Workbook(childPath);

                // Clone the theme from the master workbook
                childWorkbook.CopyTheme(masterWorkbook);

                // Determine output path
                string fileName = Path.GetFileName(childPath);
                string outPath = Path.Combine(outputFolder, fileName);

                // Save the themed workbook
                childWorkbook.Save(outPath, SaveFormat.Xlsx);
                Console.WriteLine($"Success: Theme applied to '{fileName}' and saved to '{outPath}'.");

                // Clean up
                childWorkbook.Dispose();
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: Failed to process '{childPath}'. {ex.Message}");
            }
        }

        // Clean up master workbook
        masterWorkbook.Dispose();

        Console.WriteLine("Theme cloning operation completed.");
    }
}
