// Title: Batch decrypt encrypted XLSX workbooks in C# using Aspose.Cells with a password list and log file
// Common Searches: C# code to batch decrypt password‑protected XLSX files with Aspose.Cells | How to try multiple passwords for encrypted Excel workbooks using Aspose.Cells LoadOptions | Create a decryption log while processing many Excel files in .NET | Recursive folder scan to decrypt all .xlsx files with Aspose.Cells | Save an unprotected copy of an encrypted workbook after opening with a password in C#
// Tags: batch decrypt Excel files Aspose.Cells | load encrypted workbook with password list C# | save decrypted XLSX without password Aspose.Cells | recursive XLSX folder processing .NET | decryption logging Aspose.Cells | attempt multiple passwords LoadOptions Aspose.Cells

using System;
using System.IO;
using System.Collections.Generic;
using Aspose.Cells;

namespace BatchDecrypt
{
    // The utility validates command‑line arguments, reads a text file containing possible passwords, recursively enumerates all .xlsx files in a given folder, and for each workbook attempts to open it without a password. If that fails, it iterates through the password list using Aspose.Cells LoadOptions to decrypt the file, saves an unprotected copy to an output directory, and writes success or failure details—including the password used—to a log file.
    class Program
    {
        /// <param name="args">
        /// Expected arguments:
        ///   args[0] - Path to the folder that contains the XLSX files to process.
        ///   args[1] - Path to a text file that contains possible passwords (one per line).
        ///   args[2] - Path to the output folder where decrypted files will be saved.
        ///   args[3] - (Optional) Path to a log file. If omitted, a default "decryption.log" will be created in the output folder.
        /// </param>
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args.Length < 3)
                {
                    Console.WriteLine("Usage: BatchDecrypt <inputFolder> <passwordFile> <outputFolder> [logFile]");
                    return;
                }

                string inputFolder = args[0];
                string passwordFile = args[1];
                string outputFolder = args[2];
                string logFile = args.Length >= 4 ? args[3] : Path.Combine(outputFolder, "decryption.log");

                // Ensure folders exist
                if (!Directory.Exists(inputFolder))
                {
                    Console.WriteLine($"Input folder does not exist: {inputFolder}");
                    return;
                }

                Directory.CreateDirectory(outputFolder);
                Directory.CreateDirectory(Path.GetDirectoryName(logFile) ?? ".");

                // Load passwords
                List<string> passwords = LoadPasswords(passwordFile);
                if (passwords.Count == 0)
                {
                    Console.WriteLine($"No passwords found in file: {passwordFile}");
                    return;
                }

                // Prepare log
                using (StreamWriter logWriter = new StreamWriter(logFile, append: false))
                {
                    logWriter.WriteLine($"Batch decryption started at {DateTime.Now}");
                    logWriter.WriteLine($"Input folder: {inputFolder}");
                    logWriter.WriteLine($"Output folder: {outputFolder}");
                    logWriter.WriteLine($"Password list count: {passwords.Count}");
                    logWriter.WriteLine(new string('-', 60));

                    // Process each .xlsx file
                    string[] xlsxFiles = Directory.GetFiles(inputFolder, "*.xlsx", SearchOption.AllDirectories);
                    foreach (string filePath in xlsxFiles)
                    {
                        string relativePath = Path.GetRelativePath(inputFolder, filePath);
                        string outputPath = Path.Combine(outputFolder, relativePath);
                        Directory.CreateDirectory(Path.GetDirectoryName(outputPath) ?? ".");

                        bool success = TryDecryptFile(filePath, passwords, outputPath, out string usedPassword, out string errorMessage);

                        if (success)
                        {
                            string msg = $"SUCCESS: Decrypted \"{relativePath}\" with password \"{usedPassword}\".";
                            Console.WriteLine(msg);
                            logWriter.WriteLine(msg);
                        }
                        else
                        {
                            string msg = $"FAILURE: Could not decrypt \"{relativePath}\". Reason: {errorMessage}";
                            Console.WriteLine(msg);
                            logWriter.WriteLine(msg);
                        }
                    }

                    logWriter.WriteLine($"Batch decryption completed at {DateTime.Now}");
                }

                Console.WriteLine($"Log written to: {logFile}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Loads passwords from a text file (one password per line). Empty lines are ignored.
        /// </summary>
        private static List<string> LoadPasswords(string passwordFilePath)
        {
            var list = new List<string>();
            if (!File.Exists(passwordFilePath))
            {
                Console.WriteLine($"Password file not found: {passwordFilePath}");
                return list;
            }

            foreach (var line in File.ReadAllLines(passwordFilePath))
            {
                string pwd = line.Trim();
                if (!string.IsNullOrEmpty(pwd))
                {
                    list.Add(pwd);
                }
            }

            return list;
        }

        /// <summary>
        /// Attempts to open an encrypted workbook with each password in the list.
        /// If successful, saves an unencrypted copy to the specified output path.
        /// </summary>
        /// <param name="inputPath">Full path to the encrypted XLSX file.</param>
        /// <param name="passwords">List of possible passwords.</param>
        /// <param name="outputPath">Full path where the decrypted workbook will be saved.</param>
        /// <param name="usedPassword">Outputs the password that succeeded (empty if none).</param>
        /// <param name="errorMessage">Outputs the error message if decryption fails.</param>
        /// <returns>True if decryption succeeded; otherwise false.</returns>
        private static bool TryDecryptFile(string inputPath, List<string> passwords, string outputPath,
                                           out string usedPassword, out string errorMessage)
        {
            usedPassword = string.Empty;
            errorMessage = string.Empty;

            // First, try to open without a password – the file may already be unencrypted.
            try
            {
                Workbook wbNoPwd = new Workbook(inputPath);
                // If we reach here, the file was not encrypted.
                wbNoPwd.Save(outputPath, SaveFormat.Xlsx);
                usedPassword = "(none)";
                return true;
            }
            catch (Exception)
            {
                // Expected for encrypted files – continue with password attempts.
            }

            // Try each password
            foreach (string pwd in passwords)
            {
                try
                {
                    LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx)
                    {
                        Password = pwd
                    };

                    Workbook wb = new Workbook(inputPath, loadOptions);

                    // If we loaded successfully, save without password (i.e., decrypted)
                    wb.Save(outputPath, SaveFormat.Xlsx);
                    usedPassword = pwd;
                    return true;
                }
                catch (Exception ex)
                {
                    // Capture the last exception message for reporting if all passwords fail.
                    errorMessage = ex.Message;
                    // Continue trying next password.
                }
            }

            // All passwords failed
            return false;
        }
    }
}
