// Title: Protect an Excel worksheet with a password that automatically expires after a specified interval using Aspose.Cells for .NET
// Common Searches: how to add time‑limited password protection to an Excel sheet with Aspose.Cells C# | Aspose.Cells example for storing worksheet protection expiration in custom document properties | auto‑unprotect Excel worksheet after timeout using Aspose.Cells .NET | test worksheet protection expiration behavior programmatically in C# | set ProtectionType.All with expiration timestamp in Aspose.Cells workbook
// Tags: time‑limited worksheet password protection Aspose.Cells | custom document property expiration timestamp Excel | expiration‑driven worksheet unprotect Aspose.Cells | ProtectionType.All worksheet protection C# | modify locked cell after expiration Aspose.Cells

using System;
using System.IO;
using System.Threading;
using Aspose.Cells;

namespace WorksheetProtectionWithExpiration
{
    // The sample creates a workbook, protects the first worksheet with a password using ProtectionType.All, writes the expiration UTC time to a custom document property, saves the file, then reloads it before and after the interval; when the stored time has passed the code automatically unprotects the sheet, allowing a cell update, otherwise the update fails, demonstrating time‑based worksheet protection with Aspose.Cells for .NET.
    class Program
    {
        // Constants for the demo
        private const string WorkbookPath = "ProtectedDemo.xlsx";
        private const string WorksheetPassword = "SecretPwd123";
        private static readonly TimeSpan ProtectionDuration = TimeSpan.FromSeconds(10); // expires after 10 seconds

        static void Main(string[] args)
        {
            try
            {
                // 1. Create a workbook, protect the first worksheet,
                //    and store an expiration timestamp.
                CreateAndProtectWorkbook();

                // 2. Load the workbook immediately (still protected)
                //    and attempt to modify a locked cell – should fail.
                Console.WriteLine("\n--- Attempting modification BEFORE expiration ---");
                TestModification(expectSuccess: false);

                // 3. Wait until the protection expires.
                Console.WriteLine($"\nWaiting for {ProtectionDuration.TotalSeconds + 2} seconds to let protection expire...");
                Thread.Sleep(ProtectionDuration + TimeSpan.FromSeconds(2));

                // 4. Load the workbook again, auto‑unprotect if expired,
                //    then attempt to modify the same cell – should succeed.
                Console.WriteLine("\n--- Attempting modification AFTER expiration ---");
                TestModification(expectSuccess: true);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }

            Console.WriteLine("\nDemo completed. Press any key to exit.");
            Console.ReadKey();
        }

        private static void CreateAndProtectWorkbook()
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "SensitiveData";

                // Populate some sample data
                sheet.Cells["A1"].PutValue("ID");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["A2"].PutValue(1);
                sheet.Cells["B2"].PutValue(100);
                sheet.Cells["A3"].PutValue(2);
                sheet.Cells["B3"].PutValue(200);

                // Protect the worksheet with a password (all protection types)
                sheet.Protect(ProtectionType.All, WorksheetPassword, null);
                Console.WriteLine("Worksheet protected with password.");

                // Calculate expiration timestamp (UTC) and store it as a custom document property
                DateTime expirationUtc = DateTime.UtcNow.Add(ProtectionDuration);
                if (workbook.CustomDocumentProperties.Contains("ProtectionExpiration"))
                    workbook.CustomDocumentProperties.Remove("ProtectionExpiration");
                workbook.CustomDocumentProperties.Add("ProtectionExpiration", expirationUtc.ToString("o"));
                Console.WriteLine($"Protection will expire at (UTC): {expirationUtc:O}");

                // Save the workbook
                workbook.Save(WorkbookPath);
                Console.WriteLine($"Workbook saved to '{WorkbookPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error creating workbook: {ex.Message}");
                throw;
            }
        }

        /// <param name="expectSuccess">True if the modification is expected to succeed.</param>
        private static void TestModification(bool expectSuccess)
        {
            if (!File.Exists(WorkbookPath))
            {
                Console.WriteLine($"File '{WorkbookPath}' not found. Skipping test.");
                return;
            }

            try
            {
                // Load the workbook (no password needed for opening)
                Workbook workbook = new Workbook(WorkbookPath);
                Worksheet sheet = workbook.Worksheets[0];

                // Retrieve the stored expiration timestamp
                DateTime? expirationUtc = null;
                if (workbook.CustomDocumentProperties.Contains("ProtectionExpiration"))
                {
                    string expString = workbook.CustomDocumentProperties["ProtectionExpiration"].Value.ToString();
                    if (DateTime.TryParse(expString, null, System.Globalization.DateTimeStyles.RoundtripKind, out DateTime parsed))
                        expirationUtc = parsed;
                }

                // Unprotect if the expiration time has passed
                bool shouldUnprotect = expirationUtc.HasValue && DateTime.UtcNow > expirationUtc.Value;
                if (shouldUnprotect)
                {
                    sheet.Unprotect(WorksheetPassword);
                    Console.WriteLine("Protection has expired – worksheet automatically unprotected.");
                }
                else
                {
                    Console.WriteLine("Worksheet is still protected (expiration not reached) or already unprotected.");
                }

                // Attempt to modify a locked cell (B2)
                Console.WriteLine("Attempting to write new value to cell B2...");
                sheet.Cells["B2"].PutValue(9999);

                // If we reach here, the write succeeded
                if (expectSuccess)
                {
                    Console.WriteLine("Modification succeeded as expected.");
                }
                else
                {
                    Console.WriteLine("ERROR: Modification succeeded but was expected to fail.");
                }

                // Save changes to verify persistence
                workbook.Save(WorkbookPath);
                Console.WriteLine("Workbook saved after modification.");
            }
            catch (Exception ex)
            {
                // Expected failure when worksheet is still protected
                if (expectSuccess)
                {
                    Console.WriteLine($"ERROR: Modification failed but was expected to succeed. Exception: {ex.Message}");
                }
                else
                {
                    Console.WriteLine($"Modification failed as expected. Exception: {ex.Message}");
                }
            }
        }
    }
}
