using System;
using System.IO;
using Aspose.Cells;

namespace WorksheetProtectionDemo
{
    class Program
    {
        // Path to the workbook that will be processed.
        private const string InputFilePath = "input.xlsx";
        // Path where the final workbook will be saved.
        private const string OutputFilePath = "output.xlsx";

        // The original password (case‑sensitive) used to protect the worksheet.
        private const string OriginalPassword = "Secret123";

        // An intentionally wrong password to demonstrate case‑sensitivity.
        private const string WrongPassword = "secret123";

        static void Main(string[] args)
        {
            try
            {
                // Ensure Aspose.Cells license is set if you have one.
                // License license = new License();
                // license.SetLicense("Aspose.Cells.lic");

                // Load or create the workbook.
                Workbook workbook = LoadOrCreateWorkbook(InputFilePath);

                // Work with the first worksheet.
                Worksheet sheet = workbook.Worksheets[0];
                Console.WriteLine($"Worksheet \"{sheet.Name}\" initially protected: {sheet.IsProtected}");

                // -----------------------------------------------------------------
                // 1. Remove any existing protection.
                // -----------------------------------------------------------------
                // If the worksheet is already protected with a password, we must supply it.
                // For demonstration we try both scenarios.
                if (sheet.IsProtected)
                {
                    try
                    {
                        // Attempt to unprotect with the known original password.
                        sheet.Unprotect(OriginalPassword);
                        Console.WriteLine("Worksheet successfully unprotected using the original password.");
                    }
                    catch (Exception ex)
                    {
                        // If the password is unknown or the sheet was protected without a password,
                        // try the parameter‑less overload (works only for no‑password protection).
                        Console.WriteLine($"Failed to unprotect with password: {ex.Message}");
                        try
                        {
                            sheet.Unprotect();
                            Console.WriteLine("Worksheet unprotected using parameter‑less Unprotect (no password).");
                        }
                        catch (Exception innerEx)
                        {
                            Console.WriteLine($"Unable to unprotect worksheet: {innerEx.Message}");
                            // At this point we cannot continue safely.
                            return;
                        }
                    }
                }
                else
                {
                    Console.WriteLine("Worksheet is not protected; no need to unprotect.");
                }

                Console.WriteLine($"Worksheet protected after unprotect step: {sheet.IsProtected}");

                // -----------------------------------------------------------------
                // 2. Re‑apply protection with a case‑sensitive password.
                // -----------------------------------------------------------------
                sheet.Protect(ProtectionType.All, OriginalPassword, null);
                Console.WriteLine($"Worksheet re‑protected with password \"{OriginalPassword}\". Protected flag: {sheet.IsProtected}");

                // -----------------------------------------------------------------
                // 3. Demonstrate that the password is case‑sensitive.
                // -----------------------------------------------------------------
                try
                {
                    sheet.Unprotect(WrongPassword);
                    Console.WriteLine("Unexpectedly unprotected with wrong‑case password!");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Correctly failed to unprotect with wrong‑case password \"{WrongPassword}\": {ex.Message}");
                }

                // Finally, unprotect with the correct password to allow saving without protection if desired.
                sheet.Unprotect(OriginalPassword);
                Console.WriteLine($"Worksheet finally unprotected with correct password. Protected flag: {sheet.IsProtected}");

                // Save the workbook.
                workbook.Save(OutputFilePath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{OutputFilePath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Fatal error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Loads a workbook from the specified path. If the file does not exist,
        /// a new workbook with sample data is created and saved to that path.
        /// </summary>
        /// <param name="path">Path to the workbook file.</param>
        /// <returns>An instance of <see cref="Workbook"/>.</returns>
        private static Workbook LoadOrCreateWorkbook(string path)
        {
            if (File.Exists(path))
            {
                Console.WriteLine($"Loading existing workbook from \"{path}\".");
                return new Workbook(path);
            }
            else
            {
                Console.WriteLine($"File \"{path}\" not found. Creating a new workbook with sample data.");
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];
                ws.Name = "SampleSheet";

                // Populate some sample data.
                ws.Cells["A1"].PutValue("Item");
                ws.Cells["B1"].PutValue("Quantity");
                ws.Cells["A2"].PutValue("Apples");
                ws.Cells["B2"].PutValue(10);
                ws.Cells["A3"].PutValue("Oranges");
                ws.Cells["B3"].PutValue(20);

                // Save the newly created workbook so that subsequent runs load the same file.
                wb.Save(path, SaveFormat.Xlsx);
                Console.WriteLine($"Sample workbook saved to \"{path}\".");
                return wb;
            }
        }
    }
}