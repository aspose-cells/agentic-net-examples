// Title: Protect an Excel worksheet with a password using Aspose.Cells for .NET and verify that protected cells cannot be edited
// Common Searches: C# Aspose.Cells example to protect a worksheet and test cell edit restrictions | how to check if worksheet protection prevents changes to a cell with Aspose.Cells .NET | Aspose.Cells protect worksheet password and attempt to modify a locked cell in C# | verify worksheet protection enforcement after saving workbook using Aspose.Cells | Aspose.Cells C# code to confirm a protected cell remains unchanged
// Tags: password protect worksheet Aspose.Cells .NET | worksheet protection enforcement verification C# | attempt modify locked cell Aspose.Cells | protect Excel sheet programmatically using Aspose.Cells | cell edit restriction test Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The sample creates a new workbook, writes a value to cell A1, applies full worksheet protection with a password, saves the file, then reloads it and tries to change A1 without unprotecting. After saving the attempted change, the code reloads the workbook again to confirm whether the cell value stayed unchanged, demonstrating that the protection restriction is enforced.
class Program
{
    static void Main()
    {
        // Path for the intermediate and final files
        string protectedFile = "ProtectedWorkbook.xlsx";
        string attemptFile = "AttemptModify.xlsx";

        // -----------------------------------------------------------------
        // 1. Create a new workbook and add some data
        // -----------------------------------------------------------------
        Workbook workbook = new Workbook();
        Worksheet sheet = workbook.Worksheets[0];
        sheet.Name = "DataSheet";

        // Put an initial value into cell A1
        sheet.Cells["A1"].PutValue("Original Value");
        Console.WriteLine("Initial value written to A1: Original Value");

        // -----------------------------------------------------------------
        // 2. Protect the worksheet with a password (all protection types)
        // -----------------------------------------------------------------
        string password = "SecretPwd123";
        sheet.Protect(ProtectionType.All, password, null);
        Console.WriteLine("Worksheet protected with password.");

        // Save the protected workbook
        workbook.Save(protectedFile, SaveFormat.Xlsx);
        Console.WriteLine($"Protected workbook saved as '{protectedFile}'.");

        // -----------------------------------------------------------------
        // 3. Attempt to modify the protected cell without unprotecting
        // -----------------------------------------------------------------
        try
        {
            // Load the protected workbook again to simulate a fresh operation
            Workbook loadedProtected = new Workbook(protectedFile);
            Worksheet protectedSheet = loadedProtected.Worksheets[0];

            // Try to change the value of the protected cell
            protectedSheet.Cells["A1"].PutValue("Tampered Value");
            Console.WriteLine("Attempted to modify protected cell A1 to 'Tampered Value'.");

            // Save the workbook after the attempted modification
            loadedProtected.Save(attemptFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook after attempted modification saved as '{attemptFile}'.");
        }
        catch (Exception ex)
        {
            // Aspose.Cells may throw an exception if the operation is not allowed
            Console.WriteLine($"Exception caught while modifying protected cell: {ex.Message}");
        }

        // -----------------------------------------------------------------
        // 4. Verify whether the modification was actually persisted
        // -----------------------------------------------------------------
        try
        {
            Workbook verification = new Workbook(attemptFile);
            string finalValue = verification.Worksheets[0].Cells["A1"].StringValue;
            Console.WriteLine($"Value in A1 after attempted modification: '{finalValue}'");

            if (finalValue == "Original Value")
            {
                Console.WriteLine("Edit restriction enforced: cell value unchanged.");
            }
            else if (finalValue == "Tampered Value")
            {
                Console.WriteLine("Edit restriction NOT enforced: cell value was changed.");
            }
            else
            {
                Console.WriteLine("Unexpected cell value detected.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Exception during verification: {ex.Message}");
        }

        // -----------------------------------------------------------------
        // 5. Clean up (optional)
        // -----------------------------------------------------------------
        // Uncomment the following lines if you want to delete the generated files after the run
        // File.Delete(protectedFile);
        // File.Delete(attemptFile);
    }
}
