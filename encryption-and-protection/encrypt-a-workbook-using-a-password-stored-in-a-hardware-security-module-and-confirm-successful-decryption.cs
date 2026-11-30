// Title: Encrypt an XLSX workbook with a password obtained from a Hardware Security Module and verify decryption using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells encrypt workbook with password retrieved from HSM | How to open a password‑protected XLSX using Aspose.Cells LoadOptions in .NET | Validate that decrypted Excel data matches original after Aspose.Cells encryption | Retrieve encryption key from hardware security module for Aspose.Cells workbook
// Tags: Aspose.Cells workbook encryption using HSM-derived key | Aspose.Cells LoadOptions for opening encrypted XLSX | C# verification of Excel decryption with Aspose.Cells | HSM password integration with Aspose.Cells .NET | Excel workbook protection programmatically Aspose.Cells

using System;
using Aspose.Cells;

namespace AsposeCellsHsmEncryptionDemo
{
    // The sample creates a Workbook, fills it with sample data, obtains a strong password from a simulated HSM method, assigns the password to workbook.Settings.Password, saves the file as an encrypted XLSX, then reloads the file using LoadOptions with the same HSM‑derived password, and finally checks that the decrypted cell values match the original data, outputting a success or failure message.
    class Program
    {
        // Simulated method that retrieves a password from a Hardware Security Module (HSM).
        // In a real-world scenario this would involve calls to the HSM SDK / PKCS#11 library.
        static string GetPasswordFromHsm()
        {
            // For demonstration purposes we return a hard‑coded password.
            // Replace this implementation with actual HSM interaction code.
            // Throw an exception if the HSM cannot provide the password.
            const string hsmPassword = "StrongHsmPassword!2024";
            if (string.IsNullOrEmpty(hsmPassword))
                throw new InvalidOperationException("Failed to retrieve password from HSM.");
            return hsmPassword;
        }

        static void Main(string[] args)
        {
            const string encryptedFilePath = "encrypted_workbook.xlsx";

            try
            {
                // -------------------------------------------------
                // 1. Create a workbook and populate some data.
                // -------------------------------------------------
                using (Workbook workbook = new Workbook())
                {
                    Worksheet sheet = workbook.Worksheets[0];
                    Cells cells = sheet.Cells;

                    cells["A1"].PutValue("Product");
                    cells["B1"].PutValue("Price");
                    cells["A2"].PutValue("Apple");
                    cells["B2"].PutValue(1.25);
                    cells["A3"].PutValue("Banana");
                    cells["B3"].PutValue(0.80);
                    cells["A4"].PutValue("Total");
                    cells["B4"].Formula = "=SUM(B2:B3)";

                    // Calculate formulas so the total is stored.
                    workbook.CalculateFormula();

                    // -------------------------------------------------
                    // 2. Retrieve the encryption password from the HSM.
                    // -------------------------------------------------
                    string hsmPassword = GetPasswordFromHsm();
                    Console.WriteLine("Password successfully retrieved from HSM.");

                    // -------------------------------------------------
                    // 3. Apply the password to the workbook settings.
                    // -------------------------------------------------
                    workbook.Settings.Password = hsmPassword;

                    // Verify that the workbook reports being encrypted.
                    Console.WriteLine($"Workbook.IsEncrypted before save: {workbook.Settings.IsEncrypted}");

                    // -------------------------------------------------
                    // 4. Save the encrypted workbook to disk.
                    // -------------------------------------------------
                    workbook.Save(encryptedFilePath, SaveFormat.Xlsx);
                    Console.WriteLine($"Encrypted workbook saved to '{encryptedFilePath}'.");
                }

                // -------------------------------------------------
                // 5. Load the encrypted workbook using the password.
                // -------------------------------------------------
                LoadOptions loadOptions = new LoadOptions
                {
                    Password = GetPasswordFromHsm() // Re‑use the same HSM call for decryption.
                };

                using (Workbook loadedWorkbook = new Workbook(encryptedFilePath, loadOptions))
                {
                    // Confirm that the workbook reports being encrypted (password required to open).
                    Console.WriteLine($"Loaded workbook.IsEncrypted: {loadedWorkbook.Settings.IsEncrypted}");

                    // -------------------------------------------------
                    // 6. Verify that data is correctly decrypted.
                    // -------------------------------------------------
                    Worksheet loadedSheet = loadedWorkbook.Worksheets[0];
                    Cells loadedCells = loadedSheet.Cells;

                    string productA = loadedCells["A2"].StringValue;
                    double priceA = loadedCells["B2"].DoubleValue;
                    double total = loadedCells["B4"].DoubleValue;

                    Console.WriteLine($"Decrypted data verification:");
                    Console.WriteLine($"  A2 (Product): {productA}");
                    Console.WriteLine($"  B2 (Price): {priceA}");
                    Console.WriteLine($"  B4 (Total): {total}");

                    // Simple sanity check
                    if (productA == "Apple" && Math.Abs(total - (priceA + loadedCells["B3"].DoubleValue)) < 0.0001)
                    {
                        Console.WriteLine("Decryption successful – workbook contents match original data.");
                    }
                    else
                    {
                        Console.WriteLine("Decryption failed – workbook contents do not match expected values.");
                    }
                }
            }
            catch (Exception ex)
            {
                // Any failure (including HSM access, encryption, saving, loading) will be reported here.
                Console.WriteLine($"Error: {ex.GetType().Name} - {ex.Message}");
                Console.WriteLine("Stack Trace:");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
