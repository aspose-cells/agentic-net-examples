// Title: Detect legacy XLS workbook, convert to XLSX, and encrypt with AES‑128 using Aspose.Cells for .NET
// Common Searches: C# how to check if an Excel file is XLS (Excel 97‑2003) with Aspose.Cells | Aspose.Cells convert XLS to XLSX before applying password protection in .NET | Encrypt an Excel workbook with AES 128 using Aspose.Cells after converting from legacy format | Save a workbook as encrypted XLSX and delete the temporary conversion file using Aspose.Cells C# | Determine workbook file format and set encryption options with Aspose.Cells API
// Tags: detect legacy XLS format Aspose.Cells | convert XLS to XLSX Aspose.Cells C# | apply AES 128 encryption Aspose.Cells | set workbook password Aspose.Cells | remove intermediate conversion file C#

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsEncryptionDemo
{
    // The example loads a workbook, checks its FileFormat to see if it is the legacy Excel 97‑2003 XLS type, and if so saves it as an intermediate XLSX file. It then reloads the XLSX (or the original file if already modern) and applies a password with AES‑128 encryption using Aspose.Cells before saving the final encrypted workbook. The temporary conversion file is optionally deleted.
    class Program
    {
        /// <param name="args">
        /// args[0] - path to the source workbook (required)
        /// args[1] - password to encrypt the workbook (optional, default = "Password123")
        /// </param>
        static void Main(string[] args)
        {
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: AsposeCellsEncryptionDemo <source-file> [password]");
                return;
            }

            string sourcePath = args[0];
            if (!File.Exists(sourcePath))
            {
                Console.WriteLine($"Error: File not found - {sourcePath}");
                return;
            }

            string password = args.Length > 1 ? args[1] : "Password123";

            try
            {
                // Load the source workbook
                using (Workbook sourceWb = new Workbook(sourcePath))
                {
                    // Determine if the workbook is a legacy XLS (Excel 97-2003) file
                    bool isLegacyXls = sourceWb.FileFormat == FileFormatType.Excel97To2003;

                    // Prepare the path for the intermediate XLSX (if conversion is needed)
                    string intermediateXlsxPath = Path.Combine(
                        Path.GetDirectoryName(sourcePath) ?? string.Empty,
                        Path.GetFileNameWithoutExtension(sourcePath) + "_converted.xlsx");

                    // Prepare the final encrypted output path
                    string encryptedOutputPath = Path.Combine(
                        Path.GetDirectoryName(sourcePath) ?? string.Empty,
                        Path.GetFileNameWithoutExtension(sourcePath) + "_encrypted.xlsx");

                    // If the source is legacy XLS, convert it to XLSX first
                    if (isLegacyXls)
                    {
                        Console.WriteLine("Legacy XLS format detected. Converting to XLSX...");

                        // Save as XLSX (no encryption yet)
                        sourceWb.Save(intermediateXlsxPath, SaveFormat.Xlsx);
                        Console.WriteLine($"Conversion complete: {intermediateXlsxPath}");

                        // Load the newly created XLSX for encryption
                        using (Workbook xlsxWb = new Workbook(intermediateXlsxPath))
                        {
                            ApplyEncryptionAndSave(xlsxWb, password, encryptedOutputPath);
                        }

                        // Optionally delete the intermediate file
                        try
                        {
                            File.Delete(intermediateXlsxPath);
                        }
                        catch
                        {
                            // If deletion fails, just ignore – the file is harmless.
                        }
                    }
                    else
                    {
                        // Source is already XLSX (or another modern format). Encrypt directly.
                        Console.WriteLine("Modern workbook format detected. Applying encryption directly.");
                        ApplyEncryptionAndSave(sourceWb, password, encryptedOutputPath);
                    }

                    Console.WriteLine($"Encrypted workbook saved to: {encryptedOutputPath}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Applies password encryption to the provided workbook and saves it to the given path.
        /// </summary>
        /// <param name="workbook">Workbook instance to encrypt.</param>
        /// <param name="password">Password to protect the workbook.</param>
        /// <param name="outputPath">File path where the encrypted workbook will be saved.</param>
        private static void ApplyEncryptionAndSave(Workbook workbook, string password, string outputPath)
        {
            // Set the password that will be required to open the file
            workbook.Settings.Password = password;

            // Choose a strong encryption algorithm (AES 128-bit)
            workbook.SetEncryptionOptions(EncryptionType.StrongCryptographicProvider, 128);

            // Save the workbook as XLSX with encryption applied
            workbook.Save(outputPath, SaveFormat.Xlsx);
        }
    }
}
