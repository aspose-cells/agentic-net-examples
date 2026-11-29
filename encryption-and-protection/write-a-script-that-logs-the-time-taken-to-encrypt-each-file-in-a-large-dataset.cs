// Title: C# script to batch encrypt Excel and ODS workbooks with a password and log per‑file processing time using Aspose.Cells
// Common Searches: C# program to encrypt all .xlsx files in a folder with Aspose.Cells and log time per file | How to batch password protect Excel workbooks using Aspose.Cells and measure processing speed | Recursive encryption of Excel and ODS files with Aspose.Cells while tracking elapsed milliseconds | Measure time taken to encrypt each workbook in a large dataset using Aspose.Cells .NET | Preserve directory structure when encrypting Excel files with Aspose.Cells in C#
// Tags: batch encrypt Excel workbooks Aspose.Cells | track encryption latency C# Stopwatch | preserve relative folder structure Aspose.Cells | password protect ODS files programmatically | recursive file enumeration for workbook encryption | set workbook password Aspose.Cells API

using System;
using System.IO;
using System.Diagnostics;
using Aspose.Cells;

// The C# console application accepts input and output folder paths plus a password, recursively scans the input directory for .xlsx, .xls, .xlsm, and .ods files, loads each workbook with Aspose.Cells, applies the password, saves the encrypted file to the matching output location while preserving the original folder hierarchy, and uses a Stopwatch to log the milliseconds taken for each encryption operation, reporting successes and failures to the console.
class Program
{
    static void Main(string[] args)
    {
        if (args.Length < 3)
        {
            Console.WriteLine("Usage: Program.exe <inputFolder> <outputFolder> <password>");
            return;
        }

        string inputFolder = args[0];
        string outputFolder = args[1];
        string password = args[2];

        if (!Directory.Exists(inputFolder))
        {
            Console.WriteLine($"Error: Input folder does not exist -> {inputFolder}");
            return;
        }

        // Ensure the output directory exists.
        Directory.CreateDirectory(outputFolder);

        // Gather all files recursively.
        string[] allFiles = Directory.GetFiles(inputFolder, "*.*", SearchOption.AllDirectories);
        Console.WriteLine($"Discovered {allFiles.Length} files in \"{inputFolder}\".");

        foreach (string sourcePath in allFiles)
        {
            string extension = Path.GetExtension(sourcePath).ToLowerInvariant();

            // Only process formats that Aspose.Cells can encrypt.
            if (extension != ".xlsx" && extension != ".xls" && extension != ".xlsm" && extension != ".ods")
            {
                Console.WriteLine($"Skipping unsupported file: {sourcePath}");
                continue;
            }

            // Verify the source file actually exists.
            if (!File.Exists(sourcePath))
            {
                Console.WriteLine($"Source file not found (skipped): {sourcePath}");
                continue;
            }

            // Build the destination path preserving the relative folder structure.
            string relativePath = Path.GetRelativePath(inputFolder, sourcePath);
            string destinationPath = Path.Combine(outputFolder, relativePath);
            string destinationDir = Path.GetDirectoryName(destinationPath);
            if (!string.IsNullOrEmpty(destinationDir))
            {
                Directory.CreateDirectory(destinationDir);
            }

            Stopwatch timer = Stopwatch.StartNew();

            try
            {
                // Load the workbook (no password needed for loading because we are encrypting, not decrypting).
                LoadOptions loadOptions = new LoadOptions();
                Workbook workbook = new Workbook(sourcePath, loadOptions);

                // Apply encryption password.
                workbook.Settings.Password = password;

                // Determine the appropriate SaveFormat based on the original extension.
                SaveFormat format = extension switch
                {
                    ".xlsx" => SaveFormat.Xlsx,
                    ".xls"  => SaveFormat.Excel97To2003, // Correct enum value for .xls
                    ".xlsm" => SaveFormat.Xlsm,
                    ".ods"  => SaveFormat.Ods,
                    _       => SaveFormat.Xlsx // Fallback (should never hit due to earlier filter)
                };

                // Save the encrypted workbook.
                workbook.Save(destinationPath, format);

                timer.Stop();
                Console.WriteLine($"Encrypted \"{relativePath}\" in {timer.ElapsedMilliseconds} ms.");
            }
            catch (Exception ex)
            {
                timer.Stop();
                Console.WriteLine($"Failed to encrypt \"{relativePath}\". Error: {ex.Message}");
            }
        }

        Console.WriteLine("All files processed.");
    }
}
