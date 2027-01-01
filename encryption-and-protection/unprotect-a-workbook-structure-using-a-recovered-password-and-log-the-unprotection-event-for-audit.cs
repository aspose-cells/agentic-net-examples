// Title: Unprotect an Excel workbook’s structure with a recovered password and record the action in an audit log using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# unprotect workbook structure with known password and save new file | C# log Excel workbook unprotection event to audit file using Aspose.Cells | recover password and remove workbook protection programmatically with Aspose.Cells | save unprotected copy of a protected Excel file and append audit log in .NET | handle missing workbook file error when unprotecting Excel using Aspose.Cells
// Tags: Aspose.Cells workbook unprotect method C# | audit logging Excel protection changes .NET | mask password in audit log Aspose.Cells | save unprotected workbook with suffix Aspose.Cells | file not found handling Aspose.Cells workbook load

using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookUnprotectAudit
{
    // The example validates command‑line arguments, loads a protected Excel workbook with Aspose.Cells, attempts to unprotect its structure using a recovered password, saves the unprotected version with a "_unprotected" suffix, and writes a timestamped audit entry (including a masked password and success/failure status) to audit.log, while handling missing files and unexpected errors gracefully.
    class Program
    {
        // Path to the audit log file
        private const string AuditLogPath = "audit.log";

        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args.Length < 2)
                {
                    Console.WriteLine("Usage: WorkbookUnprotectAudit.exe <protectedWorkbookPath> <recoveredPassword>");
                    return;
                }

                string workbookPath = args[0];
                string recoveredPassword = args[1];

                // Verify that the workbook file exists
                if (!File.Exists(workbookPath))
                {
                    LogEvent(workbookPath, recoveredPassword, false, "File not found.");
                    Console.WriteLine($"Error: The file \"{workbookPath}\" does not exist.");
                    return;
                }

                // Load the protected workbook
                Workbook workbook = new Workbook(workbookPath);
                Console.WriteLine($"Loaded workbook \"{workbookPath}\" successfully.");

                // Attempt to unprotect the workbook structure
                try
                {
                    workbook.Unprotect(recoveredPassword);
                    Console.WriteLine("Workbook structure unprotected successfully.");

                    // Save the unprotected workbook (overwrite original or create a new copy)
                    string unprotectedPath = Path.Combine(
                        Path.GetDirectoryName(workbookPath) ?? string.Empty,
                        Path.GetFileNameWithoutExtension(workbookPath) + "_unprotected" + Path.GetExtension(workbookPath));

                    workbook.Save(unprotectedPath);
                    Console.WriteLine($"Unprotected workbook saved as \"{unprotectedPath}\".");

                    // Log successful unprotection
                    LogEvent(workbookPath, recoveredPassword, true, $"Unprotected and saved as \"{unprotectedPath}\".");
                }
                catch (Exception ex)
                {
                    // Unprotect failed – likely wrong password or workbook not protected
                    Console.WriteLine($"Failed to unprotect workbook: {ex.Message}");
                    LogEvent(workbookPath, recoveredPassword, false, $"Unprotect failed: {ex.Message}");
                }
            }
            catch (Exception outerEx)
            {
                // Catch any unexpected errors
                Console.WriteLine($"Unexpected error: {outerEx.Message}");
                LogEvent("N/A", "N/A", false, $"Unexpected error: {outerEx.Message}");
            }
        }

        /// <param name="filePath">Path of the workbook being processed.</param>
        /// <param name="password">Password used for unprotection (masked for security).</param>
        /// <param name="success">Indicates whether the unprotection succeeded.</param>
        /// <param name="details">Additional details about the operation.</param>
        private static void LogEvent(string filePath, string password, bool success, string details)
        {
            try
            {
                string timestamp = DateTime.UtcNow.ToString("o"); // ISO 8601 format
                string maskedPassword = MaskPassword(password);
                string status = success ? "SUCCESS" : "FAILURE";

                string logLine = $"{timestamp} | File: {filePath} | Password: {maskedPassword} | Status: {status} | Details: {details}";
                File.AppendAllLines(AuditLogPath, new[] { logLine });
            }
            catch
            {
                // If logging fails, we deliberately ignore to avoid masking the original exception.
            }
        }

        /// <summary>
        /// Masks a password leaving only the first and last character visible.
        /// </summary>
        private static string MaskPassword(string password)
        {
            if (string.IsNullOrEmpty(password) || password.Length <= 2)
                return new string('*', password?.Length ?? 0);

            return password[0] + new string('*', password.Length - 2) + password[^1];
        }
    }
}
