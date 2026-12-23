using System;
using System.IO;
using Aspose.Cells;

namespace UnprotectInsertRowDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Define a temporary file path for the workbook
                string workbookPath = Path.Combine(Path.GetTempPath(), "UnprotectInsertRowDemo.xlsx");
                string password = "SecretPwd";

                // 1. Create a new workbook and populate it with sample data
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DataSheet";

                // Header
                sheet.Cells["A1"].PutValue("ID");
                sheet.Cells["B1"].PutValue("Name");

                // Data rows
                sheet.Cells["A2"].PutValue(1);
                sheet.Cells["B2"].PutValue("Alice");

                sheet.Cells["A3"].PutValue(2);
                sheet.Cells["B3"].PutValue("Bob");

                Console.WriteLine("Initial workbook created with 2 data rows.");

                // 2. Protect the worksheet with a password
                sheet.Protect(ProtectionType.All, password, null);
                Console.WriteLine($"Worksheet protected with password \"{password}\".");

                // 3. Attempt to insert a row while the sheet is still protected (should fail)
                bool insertFailedWhileProtected = false;
                try
                {
                    // Try to insert a row at index 1 (between header and first data row)
                    sheet.Cells.InsertRows(1, 1);
                    Console.WriteLine("ERROR: Row insertion succeeded while worksheet was protected (unexpected).");
                }
                catch (Exception ex)
                {
                    insertFailedWhileProtected = true;
                    Console.WriteLine($"Expected failure when inserting row on protected sheet: {ex.Message}");
                }

                // Verify that the failure actually occurred
                if (!insertFailedWhileProtected)
                {
                    Console.WriteLine("WARNING: Insertion did not throw an exception on a protected sheet. The test may be invalid on this version of Aspose.Cells.");
                }

                // 4. Unprotect the worksheet using the correct password
                try
                {
                    sheet.Unprotect(password);
                    Console.WriteLine("Worksheet successfully unprotected.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to unprotect worksheet: {ex.Message}");
                    return;
                }

                // 5. Insert a new row now that the sheet is unprotected
                try
                {
                    // Insert a blank row at index 1 (shifts existing rows down)
                    sheet.Cells.InsertRows(1, 1);
                    Console.WriteLine("Row inserted successfully after unprotecting.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Unexpected error inserting row after unprotect: {ex.Message}");
                    return;
                }

                // 6. Verify data integrity after insertion
                // Expected layout:
                // Row 1 (A1:B1) - Header
                // Row 2 (A2:B2) - Blank (new row)
                // Row 3 (A3:B3) - Original first data row (ID=1, Name=Alice)
                // Row 4 (A4:B4) - Original second data row (ID=2, Name=Bob)

                bool integrityOk = true;

                // Header check
                if (sheet.Cells["A1"].StringValue != "ID" || sheet.Cells["B1"].StringValue != "Name")
                {
                    integrityOk = false;
                    Console.WriteLine("Header values have been altered.");
                }

                // New blank row check (should be empty)
                if (!string.IsNullOrEmpty(sheet.Cells["A2"].StringValue) || !string.IsNullOrEmpty(sheet.Cells["B2"].StringValue))
                {
                    integrityOk = false;
                    Console.WriteLine("Inserted row is not blank as expected.");
                }

                // Helper to safely read integer values
                int? GetIntValue(string address)
                {
                    Cell cell = sheet.Cells[address];
                    return cell.Value == null ? (int?)null : cell.IntValue;
                }

                // First original data row now at row 3
                int? idRow3 = GetIntValue("A3");
                string nameRow3 = sheet.Cells["B3"].StringValue;
                if (idRow3 != 1 || nameRow3 != "Alice")
                {
                    integrityOk = false;
                    Console.WriteLine("First original data row has incorrect values after insertion.");
                }

                // Second original data row now at row 4
                int? idRow4 = GetIntValue("A4");
                string nameRow4 = sheet.Cells["B4"].StringValue;
                if (idRow4 != 2 || nameRow4 != "Bob")
                {
                    integrityOk = false;
                    Console.WriteLine("Second original data row has incorrect values after insertion.");
                }

                Console.WriteLine(integrityOk
                    ? "Data integrity verified after row insertion."
                    : "Data integrity check failed.");

                // 7. Save the workbook to the temporary path
                try
                {
                    workbook.Save(workbookPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved to: {workbookPath}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to save workbook: {ex.Message}");
                }

                // Clean up resources
                workbook.Dispose();

                // Optional: Open the file automatically (comment out if not desired)
                // System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(workbookPath) { UseShellExecute = true });
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unhandled exception: {ex.Message}");
            }
        }
    }
}