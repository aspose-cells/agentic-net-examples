// Title: Measure opening performance of a strongly password‑protected XLSX workbook with Aspose.Cells for .NET
// Common Searches: how to benchmark loading time of an encrypted XLSX file using Aspose.Cells in C# | C# code to test opening speed of a password protected workbook with Aspose.Cells | measure performance of Aspose.Cells loading a workbook protected by a strong password | validate that strong password encryption does not impact Excel file open time in .NET | example of using LoadOptions password timing with Aspose.Cells
// Tags: Aspose.Cells encrypted workbook load speed | C# workbook open time measurement | LoadOptions password performance Aspose.Cells | XLSX strong password encryption latency | Excel file opening latency .NET Aspose.Cells

using System;
using System.Diagnostics;
using System.IO;
using Aspose.Cells;

// The sample creates a workbook, applies a 32‑character strong password via Workbook.Settings.Password, saves it as an encrypted XLSX, confirms that opening without a password fails, then loads it with the correct password using LoadOptions while timing the operation with Stopwatch. It compares the elapsed milliseconds against a 2000 ms threshold, verifies cell data integrity, and cleans up the temporary file.
class Program
{
    // Threshold (in milliseconds) that we consider "quick" for opening an encrypted workbook.
    // Adjust as needed for the environment where the test runs.
    private const long OpenTimeThresholdMs = 2000;

    static void Main()
    {
        // Ensure Aspose.Cells license is set if you have one.
        // License license = new License();
        // license.SetLicense("Aspose.Cells.lic");

        string tempFolder = Path.GetTempPath();
        string encryptedFilePath = Path.Combine(tempFolder, "EncryptedWorkbookDemo.xlsx");

        // 1. Create a new workbook and add some data.
        Workbook workbook = new Workbook();
        Worksheet sheet = workbook.Worksheets[0];
        Cells cells = sheet.Cells;
        cells["A1"].PutValue("Item");
        cells["B1"].PutValue("Price");
        cells["A2"].PutValue("Apple");
        cells["B2"].PutValue(2.5);
        cells["A3"].PutValue("Orange");
        cells["B3"].PutValue(1.8);
        cells["A4"].PutValue("Total:");
        cells["B4"].Formula = "=SUM(B2:B3)";

        // Calculate formulas so the workbook is fully populated.
        workbook.CalculateFormula();

        // 2. Set a strong password (e.g., 32‑character random string).
        string strongPassword = "V3ry$tr0ngP@ssw0rd!2024#SecureKey1234";
        workbook.Settings.Password = strongPassword;

        // Verify that the workbook reports being encrypted before saving.
        Console.WriteLine($"Before save – IsEncrypted: {workbook.Settings.IsEncrypted}");

        // 3. Save the encrypted workbook.
        try
        {
            workbook.Save(encryptedFilePath, SaveFormat.Xlsx);
            Console.WriteLine($"Encrypted workbook saved to: {encryptedFilePath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error saving encrypted workbook: {ex.Message}");
            return;
        }

        // 4. Load the workbook without providing a password – this should fail.
        try
        {
            Workbook loadFail = new Workbook(encryptedFilePath);
            Console.WriteLine("Unexpectedly opened encrypted workbook without password!");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Expected failure when opening without password: {ex.Message}");
        }

        // 5. Load the workbook with the correct password and measure the time.
        LoadOptions loadOptions = new LoadOptions
        {
            Password = strongPassword
        };

        Stopwatch sw = new Stopwatch();
        try
        {
            sw.Start();
            Workbook loadedWorkbook = new Workbook(encryptedFilePath, loadOptions);
            sw.Stop();

            Console.WriteLine($"Loaded encrypted workbook in {sw.ElapsedMilliseconds} ms.");
            Console.WriteLine($"After load – IsEncrypted: {loadedWorkbook.Settings.IsEncrypted}");

            // Simple verification that data is intact.
            string totalValue = loadedWorkbook.Worksheets[0].Cells["B4"].StringValue;
            Console.WriteLine($"Cell B4 (Total) value after load: {totalValue}");

            // 6. Evaluate whether the opening time is within the acceptable threshold.
            if (sw.ElapsedMilliseconds <= OpenTimeThresholdMs)
            {
                Console.WriteLine("Result: Workbook opens quickly enough for modern Excel usage.");
            }
            else
            {
                Console.WriteLine($"Result: Opening time exceeds the threshold of {OpenTimeThresholdMs} ms.");
            }
        }
        catch (Exception ex)
        {
            sw.Stop();
            Console.WriteLine($"Error loading encrypted workbook with password: {ex.Message}");
        }

        // Cleanup (optional): delete the temporary file.
        try
        {
            if (File.Exists(encryptedFilePath))
            {
                File.Delete(encryptedFilePath);
                Console.WriteLine("Temporary encrypted file deleted.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to delete temporary file: {ex.Message}");
        }
    }
}
