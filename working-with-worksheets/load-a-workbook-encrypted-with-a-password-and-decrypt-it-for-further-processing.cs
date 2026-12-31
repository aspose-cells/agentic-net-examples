using System;
using Aspose.Cells;

namespace DecryptWorkbookExample
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Expects two command‑line arguments:
        /// 1. Path to the encrypted workbook file (e.g., "protected.xlsx")
        /// 2. Password used to encrypt the workbook.
        /// The program loads the workbook using the supplied password,
        /// then saves a decrypted copy named "decrypted.xlsx" in the same folder.
        /// </summary>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: DecryptWorkbookExample <encrypted_file_path> <password>");
                return;
            }

            string encryptedFilePath = args[0];
            string password = args[1];

            // Verify that the source file exists
            if (!System.IO.File.Exists(encryptedFilePath))
            {
                Console.WriteLine($"Error: File not found – \"{encryptedFilePath}\"");
                return;
            }

            try
            {
                // Prepare load options with the password
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx);
                loadOptions.Password = password; // Set the password for decryption

                // Load the encrypted workbook
                Workbook workbook = new Workbook(encryptedFilePath, loadOptions);
                Console.WriteLine("Workbook loaded successfully.");

                // OPTIONAL: Remove any write‑protection password if it exists
                if (!string.IsNullOrEmpty(workbook.Settings.WriteProtection?.Password))
                {
                    workbook.Settings.WriteProtection.Password = string.Empty;
                    Console.WriteLine("Write‑protection password cleared.");
                }

                // Save the decrypted workbook (without a password)
                string decryptedFilePath = System.IO.Path.Combine(
                    System.IO.Path.GetDirectoryName(encryptedFilePath) ?? string.Empty,
                    "decrypted.xlsx");

                // Ensure we do not unintentionally re‑apply a password on save
                workbook.Settings.Password = string.Empty; // Clears workbook opening password if any
                workbook.Save(decryptedFilePath, SaveFormat.Xlsx);
                Console.WriteLine($"Decrypted workbook saved to \"{decryptedFilePath}\".");
            }
            catch (Exception ex)
            {
                // Output full exception details – never hide failures
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.GetType().FullName);
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}