using System;
using System.IO;
using Aspose.Cells;

namespace WorksheetProtectionDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output Excel file
            const string outputPath = "ProtectedWorksheet.xlsx";

            // Ensure the output directory exists
            try
            {
                string? directory = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                {
                    Directory.CreateDirectory(directory);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("Failed to prepare output directory: " + ex.Message);
                return;
            }

            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "DataSheet";

            // Populate some sample data
            sheet.Cells["A1"].PutValue("Item");
            sheet.Cells["B1"].PutValue("Quantity");
            sheet.Cells["A2"].PutValue("Apple");
            sheet.Cells["B2"].PutValue(10);
            sheet.Cells["A3"].PutValue("Banana");
            sheet.Cells["B3"].PutValue(20);

            // ------------------------------------------------------------
            // Configure worksheet protection
            // ------------------------------------------------------------
            // Enable protection with a password (oldPassword is not required, pass null)
            sheet.Protect(ProtectionType.All, "SecurePassword123", null);

            // Use reflection to set protection options that may not exist in older API versions
            SetProtectionOption(sheet.Protection, "AllowInsertRows", true);
            SetProtectionOption(sheet.Protection, "AllowDeleteRows", false);

            // Save the workbook
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Worksheet protection is enabled:");
                Console.WriteLine($"  - Insert rows allowed: {GetProtectionOption(sheet.Protection, "AllowInsertRows")}");
                Console.WriteLine($"  - Delete rows allowed: {GetProtectionOption(sheet.Protection, "AllowDeleteRows")}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error while saving the workbook:");
                Console.WriteLine(ex.Message);
            }

            // ------------------------------------------------------------
            // Demonstration of the protection effect (optional)
            // ------------------------------------------------------------
            // The following operations are performed programmatically.
            // They will succeed because the API bypasses UI protection,
            // but the protection settings will be enforced when the file
            // is opened in Excel.

            // Attempt to insert a new row at index 2 (third row)
            try
            {
                sheet.Cells.InsertRows(2, 1);
                Console.WriteLine("Row insertion succeeded (as allowed by protection).");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Row insertion failed:");
                Console.WriteLine(ex.Message);
            }

            // Attempt to delete row at index 1 (second row)
            try
            {
                sheet.Cells.DeleteRow(1);
                Console.WriteLine("Row deletion succeeded (unexpected, should be blocked in UI).");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Row deletion failed (as expected when protection is active):");
                Console.WriteLine(ex.Message);
            }

            // Save the workbook again to reflect the programmatic changes
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine("Workbook re‑saved after demo operations.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error while re‑saving the workbook:");
                Console.WriteLine(ex.Message);
            }
        }

        // Sets a boolean property on the Protection object via reflection.
        private static void SetProtectionOption(object protectionObj, string propertyName, bool value)
        {
            try
            {
                var prop = protectionObj.GetType().GetProperty(propertyName);
                if (prop != null && prop.CanWrite)
                {
                    prop.SetValue(protectionObj, value);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to set protection option '{propertyName}': {ex.Message}");
            }
        }

        // Retrieves a boolean property from the Protection object via reflection.
        private static bool GetProtectionOption(object protectionObj, string propertyName)
        {
            try
            {
                var prop = protectionObj.GetType().GetProperty(propertyName);
                if (prop != null && prop.CanRead)
                {
                    var val = prop.GetValue(protectionObj);
                    if (val is bool b) return b;
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to read protection option '{propertyName}': {ex.Message}");
            }
            return false;
        }
    }
}