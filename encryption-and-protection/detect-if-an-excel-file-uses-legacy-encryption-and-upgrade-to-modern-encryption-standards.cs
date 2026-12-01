// Title: C# code to detect legacy encrypted Excel workbook and upgrade it to modern .xlsx encryption with Aspose.Cells
// Common Searches: how to determine if an Excel file is encrypted using Aspose.Cells in C# | upgrade password‑protected .xls to modern encrypted .xlsx with Aspose.Cells | re‑save an encrypted Excel workbook with a new password using Aspose.Cells .NET | detect legacy Excel encryption and convert to .xlsx while preserving password in C# | Aspose.Cells example for loading encrypted workbook and changing encryption type
// Tags: detect workbook encryption Aspose.Cells | upgrade legacy Excel encryption Aspose.Cells | re‑save encrypted workbook as xlsx Aspose.Cells | change Excel file password .NET Aspose.Cells | convert .xls to .xlsx with modern encryption Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Saving;

namespace ExcelEncryptionUpgrade
{
    // The sample loads an Excel file with Aspose.Cells, checks Workbook.Settings.IsEncrypted to identify legacy encryption, optionally prompts for the current password, preserves or replaces the password, and re‑saves the workbook as an .xlsx file using modern encryption.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate command‑line arguments.
            if (args.Length < 1)
            {
                Console.WriteLine("Error: Input file path is required.");
                Console.WriteLine("Usage: ExcelEncryptionUpgrade.exe <inputFilePath> [newPassword]");
                return;
            }

            string inputPath = args[0];
            string newPassword = args.Length >= 2 ? args[1] : null;

            // Prevent FileNotFoundException.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: File \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                Workbook workbook = null;
                LoadOptions loadOptions = new LoadOptions();

                // Attempt to load the workbook without a password first.
                try
                {
                    workbook = new Workbook(inputPath, loadOptions);
                }
                catch (Exception ex) when (ex.Message.Contains("Password"))
                {
                    // Workbook is password‑protected; ask the user for the current password.
                    Console.Write("The workbook is password‑protected. Enter the current password: ");
                    string currentPassword = Console.ReadLine();

                    loadOptions.Password = currentPassword;
                    workbook = new Workbook(inputPath, loadOptions);
                }

                // At this point the workbook is loaded.
                bool isEncrypted = workbook.Settings.IsEncrypted;
                Console.WriteLine($"Workbook loaded. IsEncrypted = {isEncrypted}");

                if (!isEncrypted)
                {
                    Console.WriteLine("The workbook is not encrypted. No upgrade necessary.");
                    return;
                }

                // Preserve the original password if a new one was not supplied.
                if (string.IsNullOrEmpty(newPassword))
                {
                    newPassword = loadOptions.Password ?? string.Empty;
                }

                // Apply the (new or original) password to the workbook settings.
                workbook.Settings.Password = newPassword;

                // Determine output file path.
                string outputPath = Path.Combine(
                    Path.GetDirectoryName(inputPath) ?? string.Empty,
                    Path.GetFileNameWithoutExtension(inputPath) + "_upgraded.xlsx");

                // Save the workbook. The password set in Settings will be used for encryption.
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook has been re‑saved with encryption to: {outputPath}");
                Console.WriteLine($"Password preserved: {(string.IsNullOrEmpty(newPassword) ? "none" : "yes")}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine("StackTrace:");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
