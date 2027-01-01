// Title: Load a password‑protected Excel workbook with Aspose.Cells for .NET, clear the LoadOptions password, and save it unprotected
// Common Searches: C# Aspose.Cells load Excel file with password using LoadOptions | how to remove workbook protection after opening with Aspose.Cells in .NET | clear LoadOptions.Password after workbook is loaded Aspose.Cells C# | save an unprotected copy of a password protected Excel workbook using Aspose.Cells | Aspose.Cells unprotect workbook structure programmatically C#
// Tags: load password protected Excel workbook Aspose.Cells | clear LoadOptions password property C# | unprotect workbook structure Aspose.Cells | save unprotected Excel file Aspose.Cells | protect workbook structure Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// Demonstrates creating an Excel workbook, protecting its structure with a password, loading it using LoadOptions with the password, clearing the LoadOptions.Password property after loading, unprotecting the workbook, and saving an unprotected copy using Aspose.Cells for .NET.
class Program
{
    static void Main()
    {
        // Paths for the sample files
        string protectedFile = "protected_workbook.xlsx";
        string unprotectedFile = "unprotected_workbook.xlsx";

        // The password that will protect the workbook
        const string workbookPassword = "SecretPwd123";

        // -----------------------------------------------------------------
        // STEP 1: Create a workbook, protect it with a password and save it
        // -----------------------------------------------------------------
        try
        {
            // Create a new workbook and add some data
            Workbook wbToProtect = new Workbook();
            Worksheet ws = wbToProtect.Worksheets[0];
            ws.Cells["A1"].PutValue("Sample");
            ws.Cells["B1"].PutValue(123);
            ws.Cells["A2"].PutValue(DateTime.Now);

            // Protect the entire workbook structure with a password
            wbToProtect.Protect(ProtectionType.Structure, workbookPassword);

            // Save the protected workbook
            wbToProtect.Save(protectedFile, SaveFormat.Xlsx);
            Console.WriteLine($"Protected workbook saved to '{protectedFile}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("Error during workbook creation/protection: " + ex.Message);
            return;
        }

        // ---------------------------------------------------------------
        // STEP 2: Load the password‑protected workbook using LoadOptions
        // ---------------------------------------------------------------
        Workbook loadedWb = null;
        LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx)
        {
            // Supply the password so the file can be opened
            Password = workbookPassword
        };

        try
        {
            loadedWb = new Workbook(protectedFile, loadOptions);
            Console.WriteLine("Workbook loaded successfully with password.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("Failed to load workbook with password: " + ex.Message);
            return;
        }

        // ---------------------------------------------------------------
        // STEP 3: Clear the password from LoadOptions (no longer needed)
        // ---------------------------------------------------------------
        loadOptions.Password = null;
        Console.WriteLine("LoadOptions.Password cleared after loading.");

        // ---------------------------------------------------------------
        // STEP 4: Remove the workbook protection
        // ---------------------------------------------------------------
        try
        {
            // Unprotect the workbook using the original password
            loadedWb.Unprotect(workbookPassword);

            // Additionally, clear any write‑protection password if set
            if (loadedWb.Settings.WriteProtection != null)
            {
                loadedWb.Settings.WriteProtection.Password = null;
            }

            // Save the now unprotected workbook
            loadedWb.Save(unprotectedFile, SaveFormat.Xlsx);
            Console.WriteLine($"Unprotected workbook saved to '{unprotectedFile}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("Error while removing protection: " + ex.Message);
        }
        finally
        {
            // Clean up resources
            loadedWb?.Dispose();
        }
    }
}
