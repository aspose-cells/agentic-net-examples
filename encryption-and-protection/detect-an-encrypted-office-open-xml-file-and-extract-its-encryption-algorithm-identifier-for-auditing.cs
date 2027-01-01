// Title: Detect and audit encryption status of an Office Open XML (.xlsx) workbook with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells code to check if an .xlsx workbook is encrypted | How to determine encryption status of an Excel file using Aspose.Cells without a password | Aspose.Cells detect encrypted Office Open XML workbook and read IsEncrypted flag | Audit Excel workbook encryption in .NET by inspecting Settings.IsEncrypted and Settings.Password | Using Aspose.Cells to handle CellsException when opening a protected .xlsx file
// Tags: detect encrypted xlsx Aspose.Cells | read IsEncrypted flag C# | inspect Settings.Password property Aspose.Cells | handle CellsException for protected Excel workbook | audit Excel file encryption status .NET

using System;
using System.IO;
using Aspose.Cells;

namespace EncryptedOoxmlAudit
{
    // The sample resolves a workbook path, attempts to load it with Aspose.Cells, and catches a CellsException to infer encryption. It then checks the Settings.IsEncrypted flag and, if the workbook could be opened, reports whether a password is set via Settings.Password; otherwise it notes that password information is unavailable, enabling simple auditing of Excel file encryption.
    class Program
    {
        /// <param name="args">
        /// Optional command‑line argument: full path to the workbook to audit.
        /// If omitted, the program looks for a file named "encrypted.xlsx" in the current directory.
        /// </param>
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Resolve the input file path.
            // -----------------------------------------------------------------
            string filePath = args.Length > 0 ? args[0] : "encrypted.xlsx";

            if (!File.Exists(filePath))
            {
                Console.WriteLine($"[Error] File not found: {filePath}");
                return;
            }

            bool isEncrypted = false;
            Workbook workbook = null;

            // -----------------------------------------------------------------
            // 2. Determine whether the file is encrypted.
            //    Attempt to load the workbook without a password.
            //    If a CellsException is thrown, the file is likely encrypted.
            // -----------------------------------------------------------------
            try
            {
                workbook = new Workbook(filePath);
                // If loading succeeds, check the IsEncrypted flag.
                isEncrypted = workbook.Settings.IsEncrypted;
            }
            catch (CellsException)
            {
                // The workbook could not be opened without a password – assume it is encrypted.
                isEncrypted = true;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[Error] Unable to load workbook: {ex.Message}");
                return;
            }

            if (!isEncrypted)
            {
                Console.WriteLine("The workbook is NOT encrypted.");
                return;
            }

            Console.WriteLine("The workbook is encrypted. Extracting encryption details...");

            // -----------------------------------------------------------------
            // 3. Report available encryption information.
            //    Aspose.Cells exposes limited details (IsEncrypted and Password).
            // -----------------------------------------------------------------
            try
            {
                Console.WriteLine("=== Encryption Details ===");
                Console.WriteLine($"Is Encrypted : {isEncrypted}");

                // If we managed to load the workbook (e.g., it was marked encrypted but not password‑protected)
                // we can inspect the Settings.Password property.
                if (workbook != null)
                {
                    bool passwordSet = !string.IsNullOrEmpty(workbook.Settings.Password);
                    Console.WriteLine($"Password Set : {(passwordSet ? "Yes" : "No")}");
                }
                else
                {
                    // Workbook could not be opened without a password; detailed info is unavailable.
                    Console.WriteLine("Password Set : Unknown (file requires a password)");
                }

                Console.WriteLine("=== End of Details ===");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[Error] Failed to read encryption information: {ex.Message}");
            }
        }
    }
}
