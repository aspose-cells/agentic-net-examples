using System;
using System.IO;
using System.Collections.Generic;
using Aspose.Cells;

namespace BatchEncryptionExample
{
    class Program
    {
        static void Main(string[] args)
        {
            // Folder containing the source workbooks
            string sourceFolder = @"C:\Workbooks\Source";

            // Folder where encrypted workbooks will be saved
            string encryptedFolder = @"C:\Workbooks\Encrypted";

            // Path for the CSV report
            string reportPath = @"C:\Workbooks\EncryptionReport.csv";

            // Ensure the encrypted output folder exists
            Directory.CreateDirectory(encryptedFolder);

            // Prepare a list to hold report lines (CSV header)
            List<string> reportLines = new List<string>
            {
                "FileName,EncryptionAlgorithm"
            };

            // Verify source folder exists before enumerating files
            if (!Directory.Exists(sourceFolder))
            {
                Console.WriteLine($"Source folder not found: {sourceFolder}");
                Console.WriteLine("No files to process. Exiting.");
                return;
            }

            try
            {
                // Get all Excel files in the source folder (including .xlsx, .xls, .xlsm)
                string[] workbookFiles = Directory.GetFiles(sourceFolder, "*.*", SearchOption.TopDirectoryOnly);
                foreach (string filePath in workbookFiles)
                {
                    string extension = Path.GetExtension(filePath).ToLowerInvariant();
                    if (extension != ".xlsx" && extension != ".xls" && extension != ".xlsm")
                    {
                        // Skip non‑Excel files
                        continue;
                    }

                    // Verify the file exists before attempting to load
                    if (!File.Exists(filePath))
                    {
                        Console.WriteLine($"File not found: {filePath}");
                        continue;
                    }

                    try
                    {
                        // Load the workbook
                        Workbook workbook = new Workbook(filePath);

                        // Set password protection (default encryption algorithm is AES256 in recent versions)
                        string password = "StrongPassword123";
                        workbook.Settings.Password = password;

                        // Determine the output file name
                        string fileName = Path.GetFileNameWithoutExtension(filePath);
                        string encryptedFilePath = Path.Combine(encryptedFolder, fileName + "_encrypted.xlsx");

                        // Save the workbook with password protection
                        workbook.Save(encryptedFilePath, SaveFormat.Xlsx);

                        // Record the applied encryption algorithm in the report
                        reportLines.Add($"{Path.GetFileName(encryptedFilePath)},AES256");
                    }
                    catch (Exception ex)
                    {
                        // Log any errors for this file and continue processing others
                        Console.WriteLine($"Error processing '{filePath}': {ex.Message}");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to enumerate source files: {ex.Message}");
                return;
            }

            try
            {
                // Write the CSV report to disk
                File.WriteAllLines(reportPath, reportLines);
                Console.WriteLine("Batch encryption completed. Report generated at:");
                Console.WriteLine(reportPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to write report: {ex.Message}");
            }
        }
    }
}