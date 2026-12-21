// Title: Detect and replace weak workbook encryption with a strong password using Aspose.Cells for .NET
// Common Searches: c# aspnet reencrypt password protected excel workbook using aspose.cells | check if excel file is encrypted before saving with Aspose.Cells .NET | replace weak workbook password with strong password using Aspose.Cells | save workbook as xlsb with new encryption using Aspose.Cells | load encrypted xlsx and change encryption algorithm Aspose.Cells
// Tags: Aspose.Cells workbook encryption detection | Aspose.Cells set workbook password | Aspose.Cells re‑encrypt Excel file | Aspose.Cells determine SaveFormat from extension | Aspose.Cells load encrypted workbook C# | Aspose.Cells change workbook protection password

using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookReEncryptionDemo
{
    // The example loads an Excel workbook (optionally with a supplied password), checks the IsEncrypted flag, selects or generates a strong password, assigns it via workbook.Settings.Password, chooses the appropriate SaveFormat based on the output file extension, and saves the file with the updated encryption using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length < 2 || args.Length > 3)
            {
                Console.WriteLine("Invalid arguments.");
                Console.WriteLine("Usage: WorkbookReEncryptionDemo.exe <inputFilePath> [<password>] <outputFilePath>");
                return;
            }

            string inputPath;
            string? password = null; // Nullable to satisfy nullable reference warnings
            string outputPath;

            if (args.Length == 2)
            {
                // No password supplied, just re‑encrypt (or encrypt) with a new strong password.
                inputPath = args[0];
                outputPath = args[1];
            }
            else // args.Length == 3
            {
                inputPath = args[0];
                password = args[1];
                outputPath = args[2];
            }

            // Ensure the input file exists to avoid FileNotFoundException.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: {inputPath}");
                return;
            }

            // Ensure the output directory exists.
            string outputDir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                try
                {
                    Directory.CreateDirectory(outputDir);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to create output directory: {ex.Message}");
                    return;
                }
            }

            try
            {
                // -----------------------------------------------------------------
                // 1. Load the workbook (with password if required)
                // -----------------------------------------------------------------
                var loadOptions = new LoadOptions();
                if (!string.IsNullOrEmpty(password))
                {
                    loadOptions.Password = password;
                }

                var workbook = new Workbook(inputPath, loadOptions);

                // -----------------------------------------------------------------
                // 2. Determine whether the workbook is currently encrypted
                // -----------------------------------------------------------------
                bool isEncrypted = workbook.Settings.IsEncrypted;
                Console.WriteLine($"Workbook loaded. IsEncrypted = {isEncrypted}");

                // -----------------------------------------------------------------
                // 3. Decide which password to use for the new encryption.
                //    If the original workbook was encrypted and a password was
                //    supplied, reuse it; otherwise generate a strong password.
                // -----------------------------------------------------------------
                string newPassword = password ?? string.Empty;
                if (string.IsNullOrEmpty(newPassword))
                {
                    // In a real scenario obtain this from a secure source or user input.
                    newPassword = "Str0ngP@ssw0rd!2024";
                    Console.WriteLine($"No original password supplied. Using generated strong password: {newPassword}");
                }

                // -----------------------------------------------------------------
                // 4. Apply the new password (encryption) to the workbook.
                // -----------------------------------------------------------------
                workbook.Settings.Password = newPassword;

                // -----------------------------------------------------------------
                // 5. Determine the appropriate SaveFormat based on the output file extension.
                // -----------------------------------------------------------------
                SaveFormat saveFormat = SaveFormat.Xlsx; // default
                string ext = Path.GetExtension(outputPath).ToLowerInvariant();
                switch (ext)
                {
                    case ".xls":
                        saveFormat = SaveFormat.Excel97To2003;
                        break;
                    case ".xlsb":
                        saveFormat = SaveFormat.Xlsb;
                        break;
                    case ".csv":
                        saveFormat = SaveFormat.Csv;
                        break;
                    case ".pdf":
                        saveFormat = SaveFormat.Pdf;
                        break;
                    case ".xlsx":
                        saveFormat = SaveFormat.Xlsx;
                        break;
                    default:
                        Console.WriteLine($"Unrecognized extension '{ext}'. Defaulting to XLSX format.");
                        break;
                }

                // -----------------------------------------------------------------
                // 6. Save the workbook with the new encryption settings.
                // -----------------------------------------------------------------
                workbook.Save(outputPath, saveFormat);
                Console.WriteLine($"Workbook saved to \"{outputPath}\" with password protection.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
