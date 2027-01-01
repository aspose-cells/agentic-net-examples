using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookProtectionDemo
{
    class Program
    {
        // Paths for the demo files (adjust as needed)
        private const string OriginalFile = "original_protected.xlsx";
        private const string ReprotectedFile = "reprotected.xlsx";

        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // 1. Create a sample workbook and protect its structure
                // ------------------------------------------------------------
                CreateAndProtectInitialWorkbook();

                // ------------------------------------------------------------
                // 2. Load the protected workbook, unprotect it, then protect
                //    with a new password
                // ------------------------------------------------------------
                UnprotectAndReprotectWorkbook();

                // ------------------------------------------------------------
                // 3. Verify that the new protection is in place
                // ------------------------------------------------------------
                VerifyProtection();

                Console.WriteLine("Demo completed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Creates a simple workbook, adds some data, protects the workbook
        /// structure with an initial password, and saves it to disk.
        /// </summary>
        private static void CreateAndProtectInitialWorkbook()
        {
            // Create a new workbook with a single worksheet
            Workbook wb = new Workbook();

            // Add sample data
            Worksheet ws = wb.Worksheets[0];
            ws.Name = "Data";
            ws.Cells["A1"].PutValue("Item");
            ws.Cells["B1"].PutValue("Quantity");
            ws.Cells["A2"].PutValue("Apple");
            ws.Cells["B2"].PutValue(10);
            ws.Cells["A3"].PutValue("Banana");
            ws.Cells["B3"].PutValue(20);

            // Protect the workbook structure with the password "oldpwd"
            // ProtectionType.Structure protects the workbook's sheet order, addition, deletion, etc.
            wb.Protect(ProtectionType.Structure, "oldpwd");

            // Save the workbook
            wb.Save(OriginalFile, SaveFormat.Xlsx);
            Console.WriteLine($"Created and protected workbook saved as '{OriginalFile}'.");
        }

        /// <summary>
        /// Loads the previously saved workbook, removes the old protection,
        /// then applies a new password to protect the workbook structure again.
        /// </summary>
        private static void UnprotectAndReprotectWorkbook()
        {
            // Load the workbook that is protected with the old password
            Workbook wb = new Workbook(OriginalFile);

            // Verify that it is indeed protected before attempting to unprotect
            if (!wb.IsWorkbookProtectedWithPassword)
            {
                Console.WriteLine("The workbook is not reported as protected. Aborting.");
                return;
            }

            // Unprotect using the original password
            wb.Unprotect("oldpwd");
            Console.WriteLine("Workbook successfully unprotected with the original password.");

            // Re‑apply protection using a new password "newpwd"
            wb.Protect(ProtectionType.Structure, "newpwd");
            Console.WriteLine("Workbook re‑protected with a new password.");

            // Save the re‑protected workbook
            wb.Save(ReprotectedFile, SaveFormat.Xlsx);
            Console.WriteLine($"Re‑protected workbook saved as '{ReprotectedFile}'.");
        }

        /// <summary>
        /// Loads the re‑protected workbook and checks that the protection type
        /// and password flag reflect the new settings.
        /// </summary>
        private static void VerifyProtection()
        {
            // Load the workbook that was protected with the new password
            Workbook wb = new Workbook(ReprotectedFile);

            // Check if the workbook reports being protected with a password
            bool isProtected = wb.IsWorkbookProtectedWithPassword;
            Console.WriteLine($"IsWorkbookProtectedWithPassword: {isProtected}");

            // Check the protection type stored in the workbook settings
            ProtectionType protectionType = wb.Settings.ProtectionType;
            Console.WriteLine($"Workbook Settings.ProtectionType: {protectionType}");

            // Simple verification logic
            if (isProtected && protectionType == ProtectionType.Structure)
            {
                Console.WriteLine("Verification succeeded: workbook structure is protected with the new password.");
            }
            else
            {
                Console.WriteLine("Verification failed: protection state does not match expected values.");
            }
        }
    }
}