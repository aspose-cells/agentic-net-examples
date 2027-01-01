// Title: Check if an Excel workbook uses Aspose.Cells default encryption and log a recommendation to upgrade to AES‑256 in C#
// Common Searches: C# Aspose.Cells how to determine if an Excel file is encrypted with the default algorithm | Aspose.Cells detect default workbook encryption and suggest stronger AES-256 protection | Load encrypted Excel workbook with password in C# and check encryption algorithm using Aspose.Cells | Console application to log encryption status and recommend upgrade for default encrypted Excel files | Using Workbook.Settings.IsDefaultEncrypted to identify weak encryption in .xlsx files
// Tags: Aspose.Cells default encryption detection | Workbook.Settings.IsDefaultEncrypted usage | upgrade Excel encryption to AES-256 C# | load password protected workbook Aspose.Cells | log encryption recommendation console

using System;
using Aspose.Cells;

namespace WorkbookEncryptionChecker
{
    // A C# console program that loads an Excel workbook with Aspose.Cells (optionally using a password), checks the workbook's encryption status via Settings.IsEncrypted, determines whether the default encryption algorithm was used with Settings.IsDefaultEncrypted, and writes console messages recommending an upgrade to a stronger algorithm such as AES‑256 when the default encryption is detected.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length == 0)
            {
                Console.WriteLine("Error: No workbook path supplied.");
                Console.WriteLine("Usage: WorkbookEncryptionChecker.exe <workbookPath> [password]");
                return;
            }

            string workbookPath = args[0];
            string password = args.Length > 1 ? args[1] : string.Empty;

            try
            {
                // Prepare load options – password may be empty if the workbook is not protected.
                LoadOptions loadOptions = new LoadOptions
                {
                    Password = password
                };

                // Load the workbook. If the password is incorrect for an encrypted file,
                // Aspose.Cells will throw an exception which we catch below.
                Workbook workbook = new Workbook(workbookPath, loadOptions);

                // Determine encryption status.
                bool isEncrypted = workbook.Settings.IsEncrypted;
                Console.WriteLine($"Workbook \"{workbookPath}\" encryption status: {(isEncrypted ? "Encrypted" : "Not Encrypted")}");

                if (!isEncrypted)
                {
                    // No encryption – nothing further to evaluate.
                    Console.WriteLine("No encryption detected. No recommendation needed.");
                    return;
                }

                // When encrypted, check whether the default encryption algorithm was used.
                // Aspose.Cells exposes this via the IsDefaultEncrypted property.
                bool isDefaultEncrypted = workbook.Settings.IsDefaultEncrypted;

                if (isDefaultEncrypted)
                {
                    Console.WriteLine("The workbook is encrypted using the default encryption algorithm.");
                    Console.WriteLine("Recommendation: Upgrade to a stronger encryption algorithm (e.g., AES-256) and set a custom password.");
                    Console.WriteLine("Example of upgrading (uncomment and adjust as needed):");
                    Console.WriteLine(@"    // Set a strong password");
                    Console.WriteLine(@"    workbook.Settings.Password = ""YourStrongPasswordHere"";");
                    Console.WriteLine(@"    // Optionally, specify a stronger algorithm if supported by the SDK");
                    Console.WriteLine(@"    // workbook.Settings.EncryptionAlgorithm = EncryptionAlgorithm.AES256;");
                    Console.WriteLine(@"    // Save the workbook to apply the new protection");
                    Console.WriteLine(@"    // workbook.Save(""upgraded_" + System.IO.Path.GetFileName(workbookPath) + @""");");
                }
                else
                {
                    Console.WriteLine("The workbook uses a non‑default (stronger) encryption algorithm.");
                    Console.WriteLine("No immediate upgrade recommendation is required.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                // For encrypted files with an incorrect or missing password, Aspose.Cells throws a specific exception.
                // Provide a helpful hint to the user.
                if (ex.Message.Contains("Password") || ex.Message.Contains("encrypted"))
                {
                    Console.WriteLine("If the workbook is password‑protected, ensure you supply the correct password as the second argument.");
                }
            }
        }
    }
}
