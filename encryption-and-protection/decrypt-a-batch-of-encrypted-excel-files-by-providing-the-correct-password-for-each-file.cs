// Title: Decrypt multiple password‑protected Excel files in C# using Aspose.Cells with a filename‑password mapping file
// Common Searches: C# batch decrypt encrypted Excel workbooks using Aspose.Cells and a password list | How to open many password protected .xlsx files with Aspose.Cells LoadOptions | Programmatically remove workbook encryption for all Excel files in a folder .NET | Read passwords from a text file to unlock Excel workbooks with Aspose.Cells | Save decrypted copies of protected Excel files to a new directory using Aspose.Cells
// Tags: Aspose.Cells batch workbook decryption | LoadOptions password for encrypted Excel | remove workbook encryption Aspose.Cells | decrypt multiple .xlsx files C# | filename to password mapping Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace DecryptExcelBatch
{
    // The C# utility scans a folder of encrypted Excel files, reads a text file that maps each filename to its password, loads each workbook with Aspose.Cells LoadOptions, clears the password to remove encryption, and saves the decrypted version as an .xlsx file in a subfolder, logging encryption status before and after processing.
    class Program
    {
        static void Main(string[] args)
        {
            // Resolve input arguments or use defaults
            string encryptedFolder = args.Length > 0 ? args[0] : "EncryptedFiles";
            string mappingFilePath = args.Length > 1 ? args[1] : "passwords.txt";

            // Validate folders and mapping file
            if (!Directory.Exists(encryptedFolder))
            {
                Console.WriteLine($"Error: Encrypted files folder \"{encryptedFolder}\" does not exist.");
                return;
            }

            if (!File.Exists(mappingFilePath))
            {
                Console.WriteLine($"Error: Password mapping file \"{mappingFilePath}\" not found.");
                return;
            }

            // Prepare output folder
            string decryptedFolder = Path.Combine(encryptedFolder, "DecryptedFiles");
            Directory.CreateDirectory(decryptedFolder);

            // Load password mappings
            Dictionary<string, string> passwordMap = LoadPasswordMap(mappingFilePath);
            if (passwordMap.Count == 0)
            {
                Console.WriteLine("Warning: No password entries found in the mapping file.");
            }

            // Process each file in the encrypted folder
            string[] files = Directory.GetFiles(encryptedFolder, "*.*", SearchOption.TopDirectoryOnly);
            foreach (string filePath in files)
            {
                string fileName = Path.GetFileName(filePath);
                // Skip the mapping file itself if it resides in the same folder
                if (string.Equals(filePath, Path.GetFullPath(mappingFilePath), StringComparison.OrdinalIgnoreCase))
                    continue;

                Console.WriteLine($"Processing \"{fileName}\"...");

                // Determine password (if any) for this file
                string password = null;
                if (passwordMap.TryGetValue(fileName, out string mappedPassword))
                {
                    password = mappedPassword;
                }

                try
                {
                    // LoadOptions with password (null is acceptable for non‑protected files)
                    LoadOptions loadOptions = new LoadOptions
                    {
                        Password = password
                    };

                    // Load the workbook (throws if password is wrong or missing)
                    Workbook workbook = new Workbook(filePath, loadOptions);

                    // Verify that the workbook was indeed encrypted (optional)
                    bool wasEncrypted = workbook.Settings.IsEncrypted;
                    Console.WriteLine($"  - IsEncrypted before removal: {wasEncrypted}");

                    // Remove encryption by clearing the password
                    workbook.Settings.Password = null;

                    // Save the decrypted copy
                    string outputPath = Path.Combine(decryptedFolder, fileName);
                    workbook.Save(outputPath, SaveFormat.Xlsx);

                    // Verify that the saved file is no longer encrypted
                    Workbook checkWorkbook = new Workbook(outputPath);
                    Console.WriteLine($"  - Decrypted file saved to \"{outputPath}\". IsEncrypted after save: {checkWorkbook.Settings.IsEncrypted}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"  Error processing \"{fileName}\": {ex.Message}");
                }
            }

            Console.WriteLine("Batch decryption completed.");
        }

        /// <summary>
        /// Reads a password mapping file where each line is "FileName,Password".
        /// Blank lines and lines starting with '#' are ignored.
        /// </summary>
        private static Dictionary<string, string> LoadPasswordMap(string mappingFilePath)
        {
            var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (string rawLine in File.ReadAllLines(mappingFilePath))
            {
                string line = rawLine.Trim();
                if (string.IsNullOrEmpty(line) || line.StartsWith("#"))
                    continue;

                int commaIndex = line.IndexOf(',');
                if (commaIndex <= 0 || commaIndex == line.Length - 1)
                {
                    Console.WriteLine($"  Warning: Invalid mapping line ignored: \"{line}\"");
                    continue;
                }

                string fileName = line.Substring(0, commaIndex).Trim();
                string password = line.Substring(commaIndex + 1).Trim();

                if (!map.ContainsKey(fileName))
                {
                    map.Add(fileName, password);
                }
                else
                {
                    Console.WriteLine($"  Warning: Duplicate entry for \"{fileName}\" found. Using first occurrence.");
                }
            }
            return map;
        }
    }
}
