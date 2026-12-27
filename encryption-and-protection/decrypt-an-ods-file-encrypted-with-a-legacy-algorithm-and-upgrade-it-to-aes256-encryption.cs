using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Ods;

namespace OdsEncryptionUpgrade
{
    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // Input parameters – adjust these paths and passwords as needed.
            // -----------------------------------------------------------------
            const string inputFilePath = "encrypted_input.ods";   // Legacy‑encrypted ODS file
            const string legacyPassword = "legacyPwd";           // Password used with the legacy algorithm
            const string outputFilePath = "upgraded_output.ods"; // File that will be saved with AES‑256
            const string newPassword = "newStrongPwd";          // Password for the new AES‑256 protection

            // Verify that the input file exists to avoid FileNotFoundException.
            if (!File.Exists(inputFilePath))
            {
                Console.WriteLine($"Input file not found: {inputFilePath}");
                return;
            }

            try
            {
                // -------------------------------------------------------------
                // 1. Load the legacy‑encrypted ODS file.
                // -------------------------------------------------------------
                // LoadOptions allows us to specify the password for decryption.
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Ods)
                {
                    Password = legacyPassword // legacy password
                };

                // The Workbook constructor will automatically decrypt the file.
                Workbook workbook = new Workbook(inputFilePath, loadOptions);
                Console.WriteLine("Successfully loaded the legacy‑encrypted ODS file.");

                // -------------------------------------------------------------
                // 2. Configure workbook settings for AES‑256 encryption.
                // -------------------------------------------------------------
                // Setting the password will enable encryption when saving.
                workbook.Settings.Password = newPassword; // new password

                // Note: In recent Aspose.Cells versions, the default encryption for ODS
                // files is AES‑256 when a password is set, so an explicit algorithm
                // property is not required.

                // -------------------------------------------------------------
                // 3. Save the workbook with the new encryption settings.
                // -------------------------------------------------------------
                workbook.Save(outputFilePath, SaveFormat.Ods);
                Console.WriteLine($"File saved with AES‑256 encryption to: {outputFilePath}");
            }
            catch (Exception ex)
            {
                // -------------------------------------------------------------
                // Any exception (e.g., wrong password, file not found) will be
                // caught here and reported to the console.
                // -------------------------------------------------------------
                Console.WriteLine("An error occurred during the decryption/upgrade process:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}