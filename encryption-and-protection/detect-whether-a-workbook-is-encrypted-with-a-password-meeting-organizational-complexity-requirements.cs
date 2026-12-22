// Title: Detect password protection on an Excel workbook and enforce password complexity with Aspose.Cells for .NET
// Common Searches: how to detect password protection on an XLSX file using Aspose.Cells in C# | validate Excel workbook password against corporate complexity rules with Aspose.Cells | programmatically open a password‑protected workbook using LoadOptions.Password in .NET | determine if an Excel file is encrypted before loading with Aspose.Cells | C# code to check Excel file encryption status and password strength
// Tags: encrypted workbook detection Aspose.Cells | password complexity check C# | load password‑protected XLSX with LoadOptions.Password | Excel encryption status verification .NET | corporate password policy validation Aspose.Cells

using System;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;

namespace WorkbookEncryptionChecker
{
    // The sample loads a workbook path with Aspose.Cells. It first attempts to open the file without a password; catching a CellsException that mentions a password indicates the workbook is encrypted. If a password is supplied, the code validates it against a minimum‑8‑character policy requiring uppercase, lowercase, digit and special character using regular expressions. Upon passing the complexity test, the workbook is opened with LoadOptions.Password. Console messages report encryption status, password compliance, and success or failure of opening the file.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length < 1)
            {
                Console.WriteLine("Usage: WorkbookEncryptionChecker.exe <workbookPath> [password]");
                return;
            }

            string workbookPath = args[0];
            string suppliedPassword = args.Length > 1 ? args[1] : null;

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: File not found - {workbookPath}");
                return;
            }

            bool isEncrypted = false;
            Workbook workbook = null;

            // Attempt to load without a password to see if the file is encrypted.
            try
            {
                LoadOptions lo = new LoadOptions(LoadFormat.Xlsx); // generic format, Aspose will auto‑detect
                workbook = new Workbook(workbookPath, lo);
                // If we reach here, the workbook opened successfully without a password.
                isEncrypted = false;
                Console.WriteLine("Workbook is NOT encrypted.");
            }
            catch (CellsException ex)
            {
                // Aspose.Cells throws an exception when a password is required.
                // The exact message may vary by version; we check for typical keywords.
                if (ex.Message.IndexOf("password", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    ex.Message.IndexOf("protected", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    isEncrypted = true;
                    Console.WriteLine("Workbook IS encrypted (password protected).");
                }
                else
                {
                    Console.WriteLine($"Failed to load workbook: {ex.Message}");
                    return;
                }
            }

            if (!isEncrypted)
            {
                // No further checks needed.
                return;
            }

            // At this point the workbook is encrypted.
            if (string.IsNullOrEmpty(suppliedPassword))
            {
                Console.WriteLine("No password supplied. Unable to verify password complexity or open the workbook.");
                return;
            }

            // Verify password complexity according to organizational policy.
            if (!IsPasswordComplex(suppliedPassword))
            {
                Console.WriteLine("Provided password DOES NOT meet the organizational complexity requirements.");
                Console.WriteLine("Requirements: Minimum 8 characters, at least one uppercase, one lowercase, one digit, and one special character.");
                return;
            }

            // Try to open the workbook with the supplied password.
            try
            {
                LoadOptions loWithPwd = new LoadOptions(LoadFormat.Xlsx)
                {
                    Password = suppliedPassword
                };
                Workbook wbWithPwd = new Workbook(workbookPath, loWithPwd);
                Console.WriteLine("Password is correct and meets complexity requirements. Workbook opened successfully.");
                // Optionally, you can perform additional actions on the opened workbook here.
            }
            catch (CellsException ex)
            {
                Console.WriteLine("Password is incorrect or cannot be used to open the workbook.");
                Console.WriteLine($"Error details: {ex.Message}");
            }
        }

        /// <summary>
        /// Checks whether a password satisfies typical complexity rules:
        /// - Minimum length of 8 characters
        /// - At least one uppercase letter
        /// - At least one lowercase letter
        /// - At least one digit
        /// - At least one special character (non‑alphanumeric)
        /// </summary>
        private static bool IsPasswordComplex(string password)
        {
            if (string.IsNullOrEmpty(password) || password.Length < 8)
                return false;

            bool hasUpper = Regex.IsMatch(password, "[A-Z]");
            bool hasLower = Regex.IsMatch(password, "[a-z]");
            bool hasDigit = Regex.IsMatch(password, "[0-9]");
            bool hasSpecial = Regex.IsMatch(password, "[^a-zA-Z0-9]");

            return hasUpper && hasLower && hasDigit && hasSpecial;
        }
    }
}
