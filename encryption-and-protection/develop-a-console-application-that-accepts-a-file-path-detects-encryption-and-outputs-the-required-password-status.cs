using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookEncryptionChecker
{
    class Program
    {
        static void Main(string[] args)
        {
            // Validate command‑line arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: WorkbookEncryptionChecker <path-to-workbook>");
                return;
            }

            string filePath = args[0];

            if (!File.Exists(filePath))
            {
                Console.WriteLine($"Error: The file \"{filePath}\" does not exist.");
                return;
            }

            try
            {
                // Attempt to load the workbook without providing a password.
                // If the workbook is not encrypted this will succeed.
                using (Workbook workbook = new Workbook(filePath))
                {
                    bool isEncrypted = workbook.Settings.IsEncrypted;
                    Console.WriteLine($"File: {Path.GetFileName(filePath)}");
                    Console.WriteLine($"Encryption status: {(isEncrypted ? "Password required to open" : "No password required")}");
                }
            }
            catch (CellsException ex) when (ex.Message.IndexOf("password", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                            ex.Message.IndexOf("encrypted", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                // Aspose.Cells throws a CellsException when a password is required.
                Console.WriteLine($"File: {Path.GetFileName(filePath)}");
                Console.WriteLine("Encryption status: Password required to open this workbook.");
            }
            catch (Exception ex)
            {
                // Any other unexpected errors.
                Console.WriteLine($"An unexpected error occurred while processing the file:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}