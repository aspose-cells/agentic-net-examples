// Title: How to protect an Excel worksheet with a password and later remove the protection using Aspose.Cells for .NET (C#)
// Common Searches: C# code to apply password protection to an entire worksheet with Aspose.Cells | remove worksheet protection with the same password using Aspose.Cells .NET | protect Excel sheet using ProtectionType.All and save as .xlsx in C# | unprotect a protected workbook programmatically after saving with Aspose.Cells | check IsProtected property after protecting and unprotecting a sheet in Aspose.Cells
// Tags: Aspose.Cells worksheet password protection C# | ProtectionType.All sheet protection Aspose | Unprotect worksheet with password Aspose.Cells | Save protected workbook as Xlsx using Aspose.Cells | IsProtected property check Aspose.Cells

using System;
using Aspose.Cells;

// The example creates a new Workbook, adds data to the first worksheet, applies write protection to the entire sheet with a specified password using sheet.Protect(ProtectionType.All, password, null), saves the protected file, then removes the protection with sheet.Unprotect(password), verifies the protection state before and after, and finally saves the unprotected workbook.
class Program
{
    static void Main()
    {
        // Create a new workbook
        Workbook workbook = new Workbook();

        // Access the first worksheet
        Worksheet sheet = workbook.Worksheets[0];
        sheet.Name = "ProtectedSheet";

        // Add some sample data
        sheet.Cells["A1"].PutValue("Hello");
        sheet.Cells["B1"].PutValue("World");

        // Define the password to protect the worksheet
        string password = "MySecret123";

        // Apply write protection with the password
        // ProtectionType.All protects the entire sheet
        sheet.Protect(ProtectionType.All, password, null);
        Console.WriteLine($"Worksheet protected with password: \"{password}\"");

        // Save the protected workbook
        string protectedPath = "protected.xlsx";
        workbook.Save(protectedPath, SaveFormat.Xlsx);
        Console.WriteLine($"Protected workbook saved to \"{protectedPath}\"");

        // Verify that the worksheet is indeed protected
        Console.WriteLine($"IsProtected after protect: {sheet.IsProtected}");

        // Attempt to remove protection using the same password
        try
        {
            sheet.Unprotect(password);
            Console.WriteLine("Worksheet successfully unprotected using the correct password.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error while unprotecting worksheet: {ex.Message}");
        }

        // Verify that the worksheet is no longer protected
        Console.WriteLine($"IsProtected after unprotect: {sheet.IsProtected}");

        // Save the unprotected workbook
        string unprotectedPath = "unprotected.xlsx";
        workbook.Save(unprotectedPath, SaveFormat.Xlsx);
        Console.WriteLine($"Unprotected workbook saved to \"{unprotectedPath}\"");

        // Clean up
        workbook.Dispose();
    }
}
