// Title: Batch encrypt Excel workbooks in a folder with a shared password using Aspose.Cells for .NET
// Common Searches: C# code to encrypt all .xlsx files in a directory with the same password using Aspose.Cells | How to apply password protection to multiple Excel workbooks and save them to another folder in .NET | Aspose.Cells batch workbook encryption preserving original file format | Command‑line utility for encrypting Excel files (.xlsx, .xlsm, .xlsb) with Aspose.Cells | Programmatically set workbook.Settings.Password for many workbooks in C#
// Tags: Aspose.Cells batch workbook encryption | C# encrypt Excel files password | preserve original format when saving encrypted workbook | filter supported Excel extensions .xlsx .xlsm .xlsb | command line password protection Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace EncryptWorkbooks
{
    // A console application that takes an input folder, an output folder, and a password as arguments, scans the input folder for .xlsx, .xlsm, and .xlsb files, loads each workbook with Aspose.Cells, assigns the supplied password via workbook.Settings.Password, selects the matching SaveFormat, and saves the encrypted copy to the output folder while preserving the original file name and format. It logs progress, skips unsupported files, and reports the total number of workbooks encrypted.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length != 3)
            {
                Console.WriteLine("Incorrect number of arguments.");
                Console.WriteLine("Usage: EncryptWorkbooks.exe <inputDirectory> <outputDirectory> <password>");
                return;
            }

            string inputDir = args[0];
            string outputDir = args[1];
            string password = args[2];

            if (!Directory.Exists(inputDir))
            {
                Console.WriteLine($"Input directory does not exist: {inputDir}");
                return;
            }

            // Ensure output directory exists
            if (!Directory.Exists(outputDir))
            {
                try
                {
                    Directory.CreateDirectory(outputDir);
                    Console.WriteLine($"Created output directory: {outputDir}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to create output directory: {ex.Message}");
                    return;
                }
            }

            // Supported Excel extensions for encryption
            string[] supportedExtensions = new[] { ".xlsx", ".xlsm", ".xlsb" };

            string[] files = Directory.GetFiles(inputDir);
            int processedCount = 0;

            foreach (string filePath in files)
            {
                // Verify the file actually exists
                if (!File.Exists(filePath))
                {
                    Console.WriteLine($"File not found (skipped): {filePath}");
                    continue;
                }

                string ext = Path.GetExtension(filePath);
                // Case‑insensitive check for supported extensions
                if (Array.FindIndex(supportedExtensions,
                                    e => e.Equals(ext, StringComparison.OrdinalIgnoreCase)) < 0)
                {
                    Console.WriteLine($"Skipping unsupported file: {Path.GetFileName(filePath)}");
                    continue;
                }

                try
                {
                    // Load the workbook
                    Workbook workbook = new Workbook(filePath);

                    // Apply password protection
                    workbook.Settings.Password = password;

                    // Determine appropriate save format based on original extension
                    SaveFormat saveFormat = ext.Equals(".xlsx", StringComparison.OrdinalIgnoreCase) ? SaveFormat.Xlsx :
                                            ext.Equals(".xlsm", StringComparison.OrdinalIgnoreCase) ? SaveFormat.Xlsm :
                                            SaveFormat.Xlsb; // .xlsb

                    // Determine output file path (preserve original name)
                    string outputFilePath = Path.Combine(outputDir, Path.GetFileName(filePath));

                    // Save the encrypted workbook
                    workbook.Save(outputFilePath, saveFormat);

                    Console.WriteLine($"Encrypted and saved: {Path.GetFileName(outputFilePath)}");
                    processedCount++;
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error processing file '{Path.GetFileName(filePath)}': {ex.Message}");
                }
            }

            Console.WriteLine($"Processing complete. Total files encrypted: {processedCount}");
        }
    }
}
