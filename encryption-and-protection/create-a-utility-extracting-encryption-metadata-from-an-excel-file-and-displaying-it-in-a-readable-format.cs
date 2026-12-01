// Title: C# console tool to extract Excel workbook encryption and protection details with Aspose.Cells
// Common Searches: how to get encryption status of an Excel file using Aspose.Cells in C# | list worksheet protection settings from a password‑protected workbook with Aspose.Cells .NET | retrieve write‑protection password presence from an Excel workbook programmatically in C# | extract protected range information from an Excel file using Aspose.Cells API | load encrypted Excel file with optional password using Aspose.Cells LoadOptions C#
// Tags: Aspose.Cells extract workbook encryption metadata | C# read Excel file protection flags | Aspose.Cells list worksheet protection status | C# detect write protection in Excel workbook | Aspose.Cells enumerate protected ranges

using System;
using System.IO;
using Aspose.Cells;

namespace ExcelEncryptionMetadataExtractor
{
    // A C# console utility that accepts an Excel file path (and optional password), loads the workbook with Aspose.Cells, and prints encryption metadata such as IsEncrypted, open‑password presence, default encryption flag, write‑protection status, worksheet protection states, and any defined protected ranges, while handling missing files and password errors gracefully.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length == 0)
            {
                Console.WriteLine("Error: No file path supplied.");
                Console.WriteLine("Usage: ExcelEncryptionMetadataExtractor.exe <excelFilePath> [password]");
                return;
            }

            string filePath = args[0];
            string suppliedPassword = args.Length > 1 ? args[1] : null;

            if (!File.Exists(filePath))
            {
                Console.WriteLine($"Error: File not found – {filePath}");
                return;
            }

            // Prepare load options – set password if supplied.
            LoadOptions loadOptions = new LoadOptions();
            if (!string.IsNullOrEmpty(suppliedPassword))
            {
                loadOptions.Password = suppliedPassword;
            }

            Workbook workbook = null;

            try
            {
                workbook = new Workbook(filePath, loadOptions);
            }
            catch (CellsException ex)
            {
                // Aspose.Cells throws CellsException for password issues.
                if (!string.IsNullOrEmpty(ex.Message) &&
                    ex.Message.IndexOf("password", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    Console.WriteLine("The workbook is password‑protected and the supplied password is incorrect or missing.");
                    Console.WriteLine("If you know the password, run the tool again providing it as the second argument.");
                }
                else
                {
                    Console.WriteLine($"Failed to load workbook: {ex.Message}");
                }
                return;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook: {ex.Message}");
                return;
            }

            try
            {
                // At this point the workbook is loaded.
                Console.WriteLine("=== Encryption Metadata ===");
                Console.WriteLine($"File: {filePath}");
                Console.WriteLine($"Is Encrypted (WorkbookSettings.IsEncrypted): {workbook.Settings.IsEncrypted}");

                // Password used for opening (not exposed by Aspose.Cells, will be null).
                string workbookOpenPassword = workbook.Settings.Password;
                Console.WriteLine($"Workbook Open Password Set: {(string.IsNullOrEmpty(workbookOpenPassword) ? "No" : "Yes")}");

                Console.WriteLine($"Is Default Encrypted (WorkbookSettings.IsDefaultEncrypted): {workbook.Settings.IsDefaultEncrypted}");

                // Write protection (password required to modify the file)
                string writeProtectionPassword = workbook.Settings.WriteProtection?.Password;
                Console.WriteLine($"Write Protection Password Set: {(string.IsNullOrEmpty(writeProtectionPassword) ? "No" : "Yes")}");

                // Worksheet protection details
                Console.WriteLine("\n--- Worksheet Protection Details ---");
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    if (ws.IsProtected)
                    {
                        Console.WriteLine($"Worksheet: {ws.Name}");
                        Console.WriteLine($"  Protection: Enabled");
                        Console.WriteLine($"  Password Set: {(string.IsNullOrEmpty(ws.Protection?.Password) ? "No" : "Yes")}");
                    }
                }

                // Protected ranges
                Console.WriteLine("\n--- Protected Ranges ---");
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    var ranges = ws.AllowEditRanges;
                    if (ranges != null && ranges.Count > 0)
                    {
                        Console.WriteLine($"Worksheet: {ws.Name}");
                        foreach (ProtectedRange range in ranges)
                        {
                            Console.WriteLine($"  Range Name: {range.Name}");
                            Console.WriteLine($"    Password Set: {(string.IsNullOrEmpty(range.Password) ? "No" : "Yes")}");
                        }
                    }
                }

                Console.WriteLine("\nMetadata extraction completed.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while extracting metadata: {ex.Message}");
            }
        }
    }
}
