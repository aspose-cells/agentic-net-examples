using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        const string filePath = "ProtectedWorkbook.xlsx";
        const string openingPassword = "open123";
        const string structurePassword = "struct123";

        // ------------------------------------------------------------
        // 1. Create a workbook and add some sample data
        // ------------------------------------------------------------
        Workbook wb = new Workbook();
        Worksheet ws = wb.Worksheets[0];
        ws.Name = "Data";
        ws.Cells["A1"].PutValue("Item");
        ws.Cells["B1"].PutValue("Quantity");
        ws.Cells["A2"].PutValue("Apple");
        ws.Cells["B2"].PutValue(10);
        ws.Cells["A3"].PutValue("Orange");
        ws.Cells["B3"].PutValue(20);

        // ------------------------------------------------------------
        // 2. Apply opening password (file password) and workbook structure protection
        // ------------------------------------------------------------
        // Opening password – stored in WorkbookSettings
        wb.Settings.Password = openingPassword;

        // Structure protection – protects adding/removing/renaming sheets
        wb.Protect(ProtectionType.Structure, structurePassword);

        // Save the protected workbook
        try
        {
            wb.Save(filePath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{filePath}' with opening password and structure protection.\n");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook: {ex.Message}");
            return;
        }

        // ------------------------------------------------------------
        // 3. Test opening password – attempt to load without password (should fail)
        // ------------------------------------------------------------
        try
        {
            Console.WriteLine("Attempting to open workbook without password...");
            Workbook testLoad = new Workbook(filePath); // No password supplied
            Console.WriteLine("ERROR: Workbook opened without password (unexpected).");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Expected failure: {ex.Message}");
        }

        // ------------------------------------------------------------
        // 4. Load workbook with correct opening password
        // ------------------------------------------------------------
        if (!File.Exists(filePath))
        {
            Console.WriteLine($"File '{filePath}' not found.");
            return;
        }

        LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx)
        {
            Password = openingPassword
        };

        Workbook loadedWb;
        try
        {
            loadedWb = new Workbook(filePath, loadOptions);
            Console.WriteLine("\nWorkbook opened successfully with opening password.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"\nFailed to open workbook with password: {ex.Message}");
            return;
        }

        // ------------------------------------------------------------
        // 5. Verify structure protection is present
        // ------------------------------------------------------------
        Console.WriteLine($"Workbook protection type after load: {loadedWb.Settings.ProtectionType}");

        // Attempt to add a new worksheet while structure protection is active
        try
        {
            Console.WriteLine("\nAttempting to add a worksheet while structure protection is active...");
            loadedWb.Worksheets.Add("NewSheet");
            Console.WriteLine("ERROR: Worksheet added despite structure protection (unexpected).");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Expected failure when adding sheet: {ex.Message}");
        }

        // ------------------------------------------------------------
        // 6. Unprotect workbook structure using the correct password and add a sheet
        // ------------------------------------------------------------
        try
        {
            loadedWb.Unprotect(structurePassword);
            Console.WriteLine("\nWorkbook structure unprotected successfully.");

            // Add a new worksheet after unprotecting
            Worksheet newSheet = loadedWb.Worksheets.Add("NewSheet");
            int newIndex = newSheet.Index;
            Console.WriteLine($"Worksheet '{loadedWb.Worksheets[newIndex].Name}' added after unprotecting.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to unprotect or add worksheet: {ex.Message}");
        }

        // Save the final workbook (optional)
        const string finalPath = "ProtectedWorkbook_Unprotected.xlsx";
        try
        {
            loadedWb.Save(finalPath, SaveFormat.Xlsx);
            Console.WriteLine($"\nFinal workbook saved to '{finalPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save final workbook: {ex.Message}");
        }
    }
}