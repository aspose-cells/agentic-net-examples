// Title: Check if an Excel workbook uses the default encryption algorithm with Aspose.Cells for .NET and log a security upgrade recommendation
// Common Searches: how to determine if an Excel file is encrypted with the default algorithm using Aspose.Cells C# | Aspose.Cells C# detect legacy workbook encryption (IsDefaultEncrypted) and suggest stronger protection | log recommendation to upgrade Excel workbook encryption to AES-256 when default encryption is detected with Aspose.Cells | load Excel workbook without password and inspect encryption settings using Aspose.Cells .NET | sample code for checking Workbook.Settings.IsEncrypted and IsDefaultEncrypted in Aspose.Cells
// Tags: detect default workbook encryption Aspose.Cells | Workbook.Settings.IsEncrypted check C# | recommend AES-256 for Excel protection | load password‑protected workbook with LoadOptions Aspose.Cells | log security recommendation for Excel encryption

using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookEncryptionChecker
{
    // The C# program loads an Excel file with Aspose.Cells, examines Workbook.Settings.IsEncrypted and Workbook.Settings.IsDefaultEncrypted, prints the encryption status, and logs a recommendation to upgrade to a stronger algorithm (e.g., AES‑256) when the default legacy encryption is detected. It also handles password‑protected files by catching load exceptions and suggesting the use of LoadOptions with a password.
    class Program
    {
        /// <param name="args">Command‑line arguments.</param>
        static void Main(string[] args)
        {
            if (args == null || args.Length == 0)
            {
                Console.WriteLine("Usage: WorkbookEncryptionChecker <path-to-workbook>");
                return;
            }

            string workbookPath = args[0];

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: File not found – \"{workbookPath}\"");
                return;
            }

            try
            {
                // Load the workbook. If the file is password‑protected, an exception will be thrown.
                // For the purpose of detection we only need the settings, so we attempt a plain load.
                using (Workbook workbook = new Workbook(workbookPath))
                {
                    Console.WriteLine($"Analyzing workbook: {Path.GetFileName(workbookPath)}");
                    Console.WriteLine($"Full path: {Path.GetFullPath(workbookPath)}");
                    Console.WriteLine();

                    bool isEncrypted = workbook.Settings.IsEncrypted;
                    bool isDefaultEncrypted = workbook.Settings.IsDefaultEncrypted;

                    if (isEncrypted)
                    {
                        Console.WriteLine("Status: The workbook is encrypted (password required to open).");

                        if (isDefaultEncrypted)
                        {
                            Console.WriteLine("Detail: Encryption uses the default algorithm (the legacy algorithm employed by Excel when the structure/windows are locked without a custom password).");
                            Console.WriteLine("Recommendation: Upgrade the workbook protection to a stronger algorithm (e.g., AES‑256) and set a custom, strong password.");
                        }
                        else
                        {
                            Console.WriteLine("Detail: Encryption uses a non‑default (custom) algorithm.");
                            Console.WriteLine("Recommendation: Ensure the chosen algorithm meets your organization’s security standards.");
                        }
                    }
                    else
                    {
                        Console.WriteLine("Status: The workbook is not encrypted.");
                        Console.WriteLine("Recommendation: If the workbook contains sensitive data, consider applying password protection with a strong encryption algorithm.");
                    }
                }
            }
            catch (Exception ex)
            {
                // Aspose.Cells throws a generic exception when a password is required.
                // We surface a clear message for the user.
                Console.WriteLine($"Error loading workbook: {ex.Message}");
                Console.WriteLine("If the workbook is password‑protected, provide the correct password via LoadOptions.");
                Console.WriteLine("Example:");
                Console.WriteLine("    var loadOptions = new LoadOptions { Password = \"yourPassword\" };");
                Console.WriteLine("    var workbook = new Workbook(path, loadOptions);");
            }
        }
    }
}
