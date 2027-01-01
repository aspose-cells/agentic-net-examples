// Title: Add an audit comment and enable write‑protection with author and password in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells set workbook write protection author and password | Add an audit comment to a cell and protect an Excel file with Aspose.Cells | Validate password of a write‑protected Excel workbook using Aspose.Cells in .NET | Enable recommend read‑only option when applying write protection with Aspose.Cells | Check write protection status and author after saving workbook with Aspose.Cells C#
// Tags: Aspose.Cells write-protection author attribute | Aspose.Cells insert audit comment in cell | Aspose.Cells validate workbook password | Aspose.Cells set read-only recommendation | Aspose.Cells save workbook with protection

using System;
using System.IO;
using Aspose.Cells;

namespace WriteProtectionDemo
{
    // The example creates a new Excel workbook, fills it with sample data, adds an audit comment to cell A1, configures write‑protection by specifying an author, password, and optional read‑only recommendation, saves the file, then reloads it to verify the author, protection status, password validation, and displays the stored audit comment.
    class Program
    {
        static void Main(string[] args)
        {
            const string outputPath = "WriteProtectedWorkbook.xlsx";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a new workbook and add some sample data
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Price");
                cells["A2"].PutValue("Apple");
                cells["B2"].PutValue(1.20);
                cells["A3"].PutValue("Orange");
                cells["B3"].PutValue(0.80);
                cells["A4"].PutValue("Total");
                cells["B4"].Formula = "=SUM(B2:B3)";

                // Calculate formulas so that the total is stored
                workbook.CalculateFormula();

                // ------------------------------------------------------------
                // 2. Add an audit comment to a cell (e.g., A1)
                // ------------------------------------------------------------
                // Add a comment to A1 and retrieve the Comment object
                int commentIdx = sheet.Comments.Add("A1");
                Comment comment = sheet.Comments[commentIdx];
                comment.Note = "Audit: Workbook generated on " + DateTime.UtcNow.ToString("u") + " by WriteProtectionDemo.";

                // ------------------------------------------------------------
                // 3. Configure write‑protection settings
                // ------------------------------------------------------------
                WriteProtection wp = workbook.Settings.WriteProtection;
                wp.Author = "Jane Smith";               // Author for audit tracking
                wp.Password = "SecurePass!2024";        // Password required to modify the workbook
                wp.RecommendReadOnly = true;           // Recommend opening as read‑only (optional)

                // ------------------------------------------------------------
                // 4. Save the workbook
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}' with write‑protection enabled.");

                // ------------------------------------------------------------
                // 5. Verify protection status by re‑loading the file (if it exists)
                // ------------------------------------------------------------
                if (File.Exists(outputPath))
                {
                    try
                    {
                        Workbook loaded = new Workbook(outputPath);
                        WriteProtection loadedWp = loaded.Settings.WriteProtection;

                        Console.WriteLine($"Author recorded: {loadedWp.Author}");
                        Console.WriteLine($"Is write protected: {loadedWp.IsWriteProtected}");
                        Console.WriteLine($"Recommend read‑only: {loadedWp.RecommendReadOnly}");

                        // Validate the password
                        bool passwordValid = loadedWp.ValidatePassword("SecurePass!2024");
                        Console.WriteLine($"Password validation result: {passwordValid}");

                        // Show the audit comment (if any)
                        if (loaded.Worksheets[0].Comments.Count > 0)
                        {
                            Comment loadedComment = loaded.Worksheets[0].Comments[0];
                            Console.WriteLine($"Audit comment in A1: {loadedComment.Note}");
                        }
                    }
                    catch (Exception loadEx)
                    {
                        Console.Error.WriteLine("Error while loading or verifying the workbook:");
                        Console.Error.WriteLine(loadEx.Message);
                    }
                }
                else
                {
                    Console.Error.WriteLine($"File '{outputPath}' was not found for verification.");
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while creating the write‑protected workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
