using System;
using System.IO;
using Aspose.Cells;

namespace RemoveWorkbookPasswords
{
    class Program
    {
        /// <summary>
        /// Removes workbook passwords from all Excel files in a given directory and archives the original encrypted files.
        /// Usage:
        ///   RemoveWorkbookPasswords.exe <directoryPath> [password]
        /// If a password is supplied, it will be used for all files. If omitted, the program will attempt to open each file
        /// without a password first and, on failure, will skip the file.
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length < 1 || args.Length > 2)
            {
                Console.WriteLine("Invalid arguments.");
                Console.WriteLine("Usage: RemoveWorkbookPasswords.exe <directoryPath> [password]");
                return;
            }

            string targetDirectory = args[0];
            string commonPassword = args.Length == 2 ? args[1] : null;

            if (!Directory.Exists(targetDirectory))
            {
                Console.WriteLine($"Error: Directory \"{targetDirectory}\" does not exist.");
                return;
            }

            // Create (or clean) archive folder
            string archiveDirectory = Path.Combine(targetDirectory, "archive");
            Directory.CreateDirectory(archiveDirectory);

            // Supported Excel extensions
            string[] extensions = new[] { ".xlsx", ".xls", ".xlsm", ".xlsb" };

            string[] files = Directory.GetFiles(targetDirectory, "*.*", SearchOption.TopDirectoryOnly);
            foreach (string filePath in files)
            {
                // Ensure the file actually exists before processing
                if (!File.Exists(filePath))
                {
                    Console.WriteLine($"File not found: {filePath}");
                    continue;
                }

                if (Array.IndexOf(extensions, Path.GetExtension(filePath).ToLowerInvariant()) < 0)
                {
                    // Not an Excel workbook – skip
                    continue;
                }

                Console.WriteLine($"Processing file: {Path.GetFileName(filePath)}");

                Workbook workbook = null;
                bool loaded = false;

                // Attempt to load without password (if no common password supplied)
                if (string.IsNullOrEmpty(commonPassword))
                {
                    try
                    {
                        workbook = new Workbook(filePath);
                        loaded = true;
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"  Unable to open without password: {ex.Message}");
                    }
                }

                // If not loaded yet, try with the supplied password (if any)
                if (!loaded && !string.IsNullOrEmpty(commonPassword))
                {
                    try
                    {
                        LoadOptions loadOptions = new LoadOptions { Password = commonPassword };
                        workbook = new Workbook(filePath, loadOptions);
                        loaded = true;
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"  Failed to open with provided password: {ex.Message}");
                    }
                }

                if (!loaded || workbook == null)
                {
                    Console.WriteLine("  Skipping file (cannot open).");
                    continue;
                }

                // Archive the original encrypted file
                try
                {
                    string archivePath = Path.Combine(archiveDirectory, Path.GetFileName(filePath));
                    File.Copy(filePath, archivePath, overwrite: true);
                    Console.WriteLine($"  Archived original to: {archivePath}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"  Failed to archive original file: {ex.Message}");
                    // Continue processing; we still want to remove the password if possible
                }

                // Remove any password protection
                try
                {
                    // Clear the opening password
                    workbook.Settings.Password = null;

                    // Clear write protection if it exists (some versions expose it via Settings.WriteProtection)
                    // If the property is not available, this block safely does nothing.
                    try
                    {
                        // Attempt to clear write protection password if the API exists
                        var writeProtectionPasswordProp = workbook.Settings.GetType().GetProperty("WriteProtectionPassword");
                        if (writeProtectionPasswordProp != null && writeProtectionPasswordProp.CanWrite)
                        {
                            writeProtectionPasswordProp.SetValue(workbook.Settings, null);
                        }
                    }
                    catch
                    {
                        // Ignored – property may not exist in this version
                    }

                    // Save the workbook back to the original location (unprotected)
                    workbook.Save(filePath);
                    Console.WriteLine("  Password removed and workbook saved.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"  Failed to save unprotected workbook: {ex.Message}");
                }
            }

            Console.WriteLine("Processing completed.");
        }
    }
}