// Title: Catch the exception thrown when unprotecting an Aspose.Cells worksheet with an invalid password in C#
// Common Searches: Aspose.Cells C# how to catch exception for wrong worksheet password | example of unprotecting Excel sheet with incorrect password using Aspose.Cells | detect failed worksheet unprotect attempt Aspose.Cells .NET | verify worksheet remains protected after wrong password Aspose.Cells | try-catch unprotect method Aspose.Cells worksheet protection
// Tags: unprotect worksheet with invalid password Aspose.Cells | exception handling worksheet protection C# | worksheet.IsProtected verification Aspose.Cells | protect and unprotect Excel sheet Aspose.Cells API | Aspose.Cells password protection error handling

using System;
using Aspose.Cells;

// The sample creates a workbook, protects the first worksheet with a known password, then attempts to unprotect it using an incorrect password inside a try‑catch block, captures and displays the exception message, confirms the sheet stays protected, and saves the file.
class Program
{
    static void Main()
    {
        // Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet worksheet = workbook.Worksheets[0];
        worksheet.Name = "ProtectedSheet";

        // Protect the worksheet with a known password
        const string correctPassword = "Secret123";
        worksheet.Protect(ProtectionType.All, correctPassword, null);
        Console.WriteLine($"Worksheet protected: {worksheet.IsProtected}");

        // Attempt to unprotect using an incorrect password
        const string wrongPassword = "WrongPass";
        try
        {
            worksheet.Unprotect(wrongPassword);
            Console.WriteLine("Worksheet unprotected with wrong password (unexpected).");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Exception caught while unprotecting with wrong password: {ex.Message}");
        }

        // Verify that the worksheet is still protected
        Console.WriteLine($"Worksheet still protected after failed attempt: {worksheet.IsProtected}");

        // Save the workbook to demonstrate that the file is still valid
        const string outputPath = "UnprotectDemo.xlsx";
        workbook.Save(outputPath);
        Console.WriteLine($"Workbook saved to \"{outputPath}\"");
    }
}
