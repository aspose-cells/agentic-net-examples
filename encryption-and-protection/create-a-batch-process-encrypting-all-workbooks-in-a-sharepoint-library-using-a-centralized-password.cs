// Title: Encrypt all Excel workbooks in a SharePoint library with a single password using Aspose.Cells for .NET
// Common Searches: C# code to encrypt every Excel file in a SharePoint folder using Aspose.Cells | how to apply a single password to multiple workbooks with Aspose.Cells .NET | recursive encryption of .xlsx, .xls, .xlsm and .xlsb files programmatically | set strong 128‑bit encryption for Excel workbooks in a SharePoint library | batch protect Excel workbooks stored on SharePoint with Aspose.Cells
// Tags: Aspose.Cells encrypt workbook password .NET | batch encrypt Excel files Aspose.Cells | apply 128-bit encryption Aspose.Cells | process SharePoint library Excel workbooks C# | recursive Excel workbook protection Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace SharePointWorkbookEncryption
{
    // The sample scans a folder that represents a SharePoint library, recursively finds Excel files (.xlsx, .xls, .xlsm, .xlsb), loads each workbook with Aspose.Cells, assigns a common password, sets strong 128‑bit encryption, and saves the workbook back in its original format, overwriting the original files while handling errors.
    class Program
    {
        // Centralized password for all workbooks
        private const string WorkbookPassword = "YourCentralPassword";

        // Local folder path that simulates a SharePoint library (replace with actual path)
        private const string LocalFolderPath = @"C:\SharePointLibrary";

        static void Main(string[] args)
        {
            Console.WriteLine("Starting batch encryption of workbooks...");

            try
            {
                if (!Directory.Exists(LocalFolderPath))
                {
                    Console.WriteLine($"Error: The folder \"{LocalFolderPath}\" does not exist.");
                    return;
                }

                // Retrieve all files in the folder (including subfolders)
                string[] allFiles = Directory.GetFiles(LocalFolderPath, "*.*", SearchOption.AllDirectories);
                Console.WriteLine($"Found {allFiles.Length} files in folder \"{LocalFolderPath}\".");

                foreach (string filePath in allFiles)
                {
                    string fileName = Path.GetFileName(filePath);

                    // Process only Excel files (based on extension)
                    if (!IsExcelFile(fileName))
                    {
                        Console.WriteLine($"Skipping non‑Excel file: {fileName}");
                        continue;
                    }

                    try
                    {
                        // Ensure the file exists before loading
                        if (!File.Exists(filePath))
                        {
                            Console.WriteLine($"File not found: {filePath}");
                            continue;
                        }

                        // Load workbook with Aspose.Cells
                        using (Workbook workbook = new Workbook(filePath))
                        {
                            // Apply password protection and encryption options
                            workbook.Settings.Password = WorkbookPassword;
                            workbook.SetEncryptionOptions(EncryptionType.StrongCryptographicProvider, 128);

                            // Determine the appropriate save format based on original extension
                            SaveFormat format = GetSaveFormat(fileName);

                            // Save encrypted workbook back to the same location (overwrites original)
                            workbook.Save(filePath, format);
                        }

                        Console.WriteLine($"Encrypted: {fileName}");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Error processing \"{fileName}\": {ex.Message}");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }

            Console.WriteLine("Batch encryption completed.");
        }

        private static bool IsExcelFile(string fileName)
        {
            string ext = Path.GetExtension(fileName).ToLowerInvariant();
            return ext == ".xlsx" || ext == ".xls" || ext == ".xlsm" || ext == ".xlsb";
        }

        private static SaveFormat GetSaveFormat(string fileName)
        {
            string ext = Path.GetExtension(fileName).ToLowerInvariant();
            return ext switch
            {
                ".xlsx" => SaveFormat.Xlsx,
                ".xls"  => SaveFormat.Excel97To2003,
                ".xlsm" => SaveFormat.Xlsm,
                ".xlsb" => SaveFormat.Xlsb,
                _ => SaveFormat.Xlsx
            };
        }
    }
}
