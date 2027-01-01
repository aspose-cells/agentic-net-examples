using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsNetworkLoad
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the workbook on a network share.
            // Example: \\fileserver\shared\Documents\Sample.xlsx
            string networkFilePath = @"\\fileserver\shared\Documents\Sample.xlsx";

            // Verify that the file exists before attempting to load.
            if (!File.Exists(networkFilePath))
            {
                Console.WriteLine($"[Error] File not found: {networkFilePath}");
                return;
            }

            Workbook workbook = null;
            bool isEncrypted = false;

            try
            {
                // Try to load the workbook without a password.
                LoadOptions loadOptions = new LoadOptions();
                workbook = new Workbook(networkFilePath, loadOptions);

                // If loading succeeds, determine encryption status.
                // A workbook that was saved with a password will have the password stored in Settings.Password.
                isEncrypted = !string.IsNullOrEmpty(workbook.Settings.Password);
                Console.WriteLine("[Info] Workbook loaded successfully.");
            }
            catch (CellsException)
            {
                // Assume the exception is due to a password-protected (encrypted) workbook.
                isEncrypted = true;
                Console.WriteLine("[Warning] Workbook is encrypted and requires a password to open.");
                // Optionally, load with a known password:
                // string password = "yourPassword";
                // LoadOptions opt = new LoadOptions { Password = password };
                // workbook = new Workbook(networkFilePath, opt);
            }
            catch (UnauthorizedAccessException uex)
            {
                // Permission issue accessing the network share.
                Console.WriteLine("[Error] Access denied when trying to read the file.");
                Console.WriteLine($"        Message: {uex.Message}");
                Console.WriteLine($"        Path: {networkFilePath}");
                return;
            }
            catch (IOException ioex)
            {
                // General I/O errors (e.g., network unavailable).
                Console.WriteLine("[Error] I/O error while accessing the file.");
                Console.WriteLine($"        Message: {ioex.Message}");
                return;
            }
            catch (Exception ex)
            {
                // Any other unexpected errors.
                Console.WriteLine("[Error] Unexpected error while loading the workbook.");
                Console.WriteLine($"        Message: {ex.Message}");
                return;
            }

            // Report encryption status.
            if (workbook != null)
            {
                Console.WriteLine($"[Info] Encryption status: {(isEncrypted ? "Encrypted" : "Not encrypted")}");
                // Additional check: if a password is set in the workbook settings.
                if (!string.IsNullOrEmpty(workbook.Settings.Password))
                {
                    Console.WriteLine("[Info] Workbook has a password set in its settings.");
                }
            }

            // Clean up.
            workbook?.Dispose();
            Console.WriteLine("[Info] Processing completed.");
        }
    }
}