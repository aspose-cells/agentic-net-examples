// Title: Verify opening a password‑protected Excel workbook on another machine with Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells example to open a password protected .xlsx file on a different computer | how to test workbook encryption persistence across machines using Aspose.Cells | load encrypted Excel workbook with LoadOptions password in Aspose.Cells C# | check if Excel file saved with Aspose.Cells is still encrypted when reopened | Aspose.Cells handling of wrong password exception when loading encrypted workbook
// Tags: Aspose.Cells password protect Excel file C# | LoadOptions password usage Aspose.Cells | Check IsEncrypted property Aspose.Cells | Handle wrong password exception Aspose.Cells | Verify workbook encryption persistence Aspose.Cells

using System;
using Aspose.Cells;

namespace WorkbookEncryptionVerification
{
    // The sample creates a workbook, encrypts it by setting Settings.Password, saves it as an .xlsx file, then reloads it on a simulated separate machine using LoadOptions with the same password to confirm the IsEncrypted flag and data integrity. It also demonstrates the expected failures when opening the file without a password or with an incorrect password.
    class Program
    {
        static void Main(string[] args)
        {
            const string password = "Secret123";
            const string filePath = "EncryptedWorkbook.xlsx";

            try
            {
                // -------------------------------------------------
                // 1. Create a new workbook and add sample data
                // -------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DataSheet";
                sheet.Cells["A1"].PutValue("ID");
                sheet.Cells["B1"].PutValue("Name");
                sheet.Cells["A2"].PutValue(1);
                sheet.Cells["B2"].PutValue("Alice");
                sheet.Cells["A3"].PutValue(2);
                sheet.Cells["B3"].PutValue("Bob");

                // -------------------------------------------------
                // 2. Encrypt the workbook with a password
                // -------------------------------------------------
                workbook.Settings.Password = password;

                // Save the encrypted workbook
                workbook.Save(filePath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved as encrypted file: {filePath}");

                // Verify that the workbook reports being encrypted
                Console.WriteLine($"IsEncrypted after save: {workbook.Settings.IsEncrypted}");

                // -------------------------------------------------
                // 3. Simulate opening the file on another machine
                // -------------------------------------------------
                // LoadOptions with the correct password
                LoadOptions loadOptions = new LoadOptions
                {
                    Password = password
                };

                Workbook loadedWorkbook = new Workbook(filePath, loadOptions);
                Console.WriteLine("Workbook opened on 'another machine' with correct password.");

                // Verify encryption flag after loading
                Console.WriteLine($"IsEncrypted after load: {loadedWorkbook.Settings.IsEncrypted}");

                // Verify that the data matches the original workbook
                Worksheet loadedSheet = loadedWorkbook.Worksheets["DataSheet"];
                bool dataMatches =
                    loadedSheet.Cells["A2"].IntValue == 1 &&
                    loadedSheet.Cells["B2"].StringValue == "Alice" &&
                    loadedSheet.Cells["A3"].IntValue == 2 &&
                    loadedSheet.Cells["B3"].StringValue == "Bob";

                Console.WriteLine($"Data verification result: {(dataMatches ? "PASS" : "FAIL")}");

                // -------------------------------------------------
                // 4. Attempt to open without a password (should fail)
                // -------------------------------------------------
                try
                {
                    Workbook wrongLoad = new Workbook(filePath);
                    Console.WriteLine("ERROR: Workbook opened without password, which should not happen.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Expected failure when opening without password: {ex.Message}");
                }

                // -------------------------------------------------
                // 5. Attempt to open with an incorrect password (should fail)
                // -------------------------------------------------
                try
                {
                    LoadOptions wrongPasswordOptions = new LoadOptions
                    {
                        Password = "WrongPassword"
                    };
                    Workbook wrongPasswordWorkbook = new Workbook(filePath, wrongPasswordOptions);
                    Console.WriteLine("ERROR: Workbook opened with wrong password, which should not happen.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Expected failure when opening with wrong password: {ex.Message}");
                }
            }
            catch (Exception e)
            {
                Console.WriteLine($"An unexpected error occurred: {e.Message}");
                Console.WriteLine(e.StackTrace);
            }
        }
    }
}
