// Title: Detect and preserve the original format of an encrypted OOXML Excel file using Aspose.Cells for .NET
// Common Searches: C# how to load an encrypted .xlsx file with Aspose.Cells and read its original format | Aspose.Cells detect workbook format after opening a password‑protected Excel file | Decrypt an Excel workbook with Aspose.Cells and save it in the same format programmatically | Verify that a decrypted Excel file remains compatible after removing the password using Aspose.Cells | LoadOptions Password usage for encrypted OOXML workbooks in Aspose.Cells C#
// Tags: Aspose.Cells load encrypted OOXML workbook | detect workbook file format with Aspose.Cells | save decrypted Excel in original format C# | LoadOptions password property Aspose.Cells | verify decrypted workbook compatibility .NET

using System;
using System.IO;
using Aspose.Cells;

namespace DetectEncryptedOOXML
{
    // The example shows how to open a password‑protected OOXML Excel file with Aspose.Cells LoadOptions, retrieve the workbook's FileFormat, choose a matching SaveFormat (Xlsx or Xlsb), save the file without a password while preserving its original format, and finally reload the saved file to confirm compatibility.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: DetectEncryptedOOXML <encryptedFilePath> <password> [outputFilePath]");
                return;
            }

            string encryptedFilePath = args[0];
            string password = args[1];
            string outputFilePath = args.Length >= 3
                ? args[2]
                : Path.Combine(
                    Path.GetDirectoryName(encryptedFilePath) ?? Directory.GetCurrentDirectory(),
                    Path.GetFileNameWithoutExtension(encryptedFilePath) + "_decrypted" + Path.GetExtension(encryptedFilePath));

            // Ensure the encrypted file exists
            if (!File.Exists(encryptedFilePath))
            {
                Console.WriteLine($"Error: File not found - {encryptedFilePath}");
                return;
            }

            try
            {
                // Load the encrypted workbook with the supplied password
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx)
                {
                    Password = password
                };

                using (Workbook workbook = new Workbook(encryptedFilePath, loadOptions))
                {
                    // Detect the original file format
                    FileFormatType format = workbook.FileFormat;
                    Console.WriteLine($"Detected file format: {format}");

                    // Choose a save format compatible with the detected type
                    SaveFormat saveFormat = format switch
                    {
                        FileFormatType.Xlsx => SaveFormat.Xlsx,
                        FileFormatType.Xlsb => SaveFormat.Xlsb,
                        _ => SaveFormat.Xlsx // Fallback for other formats
                    };

                    // Ensure the output directory exists
                    string? outputDir = Path.GetDirectoryName(outputFilePath);
                    if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                    {
                        Directory.CreateDirectory(outputDir);
                    }

                    // Save the workbook without a password (decrypted)
                    workbook.Save(outputFilePath, saveFormat);
                    Console.WriteLine($"Workbook saved to: {outputFilePath}");

                    // Verify that the decrypted file can be loaded without a password
                    try
                    {
                        using (Workbook verifyWb = new Workbook(outputFilePath))
                        {
                            Console.WriteLine("Verification load succeeded. The decrypted workbook is compatible.");
                            Console.WriteLine($"Verified format: {verifyWb.FileFormat}");
                        }
                    }
                    catch (Exception verifyEx)
                    {
                        Console.WriteLine("Verification load failed:");
                        Console.WriteLine(verifyEx.Message);
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
