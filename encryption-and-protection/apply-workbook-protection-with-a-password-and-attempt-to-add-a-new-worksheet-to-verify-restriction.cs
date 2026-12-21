// Title: Protect workbook structure with a password and verify that adding worksheets is blocked using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# protect workbook structure with password and prevent new worksheets | how to check IsWorkbookProtectedWithPassword after saving workbook in Aspose.Cells | exception thrown when adding worksheet to password protected workbook using Aspose.Cells | save and reload password protected Excel file with Aspose.Cells .NET
// Tags: workbook structure protection Aspose.Cells | password protected Excel file .NET | disable worksheet creation Aspose.Cells | IsWorkbookProtectedWithPassword check | save workbook as Xlsx with protection Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The example creates an XLSX workbook, writes a value to the default sheet, applies structure protection with a password, confirms the protection flag, attempts to add a new worksheet (which raises an exception), saves the protected file, reloads it, and verifies that the protection persists.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook (default format is XLSX)
            Workbook workbook = new Workbook();

            // Put a simple value in the default worksheet
            Worksheet defaultSheet = workbook.Worksheets[0];
            defaultSheet.Name = "ProtectedSheet";
            defaultSheet.Cells["A1"].PutValue("This workbook is protected.");

            // Protect the workbook structure with a password.
            // ProtectionType.Structure prevents adding, removing, or renaming worksheets.
            string password = "Secret123";
            workbook.Protect(ProtectionType.Structure, password);

            // Verify that the workbook reports being protected with a password
            Console.WriteLine("Is workbook protected with password? " + workbook.IsWorkbookProtectedWithPassword);

            // Attempt to add a new worksheet – this should fail because the structure is protected
            try
            {
                // Worksheets.Add(string) returns a Worksheet object; attempting to add should raise an exception
                Worksheet newSheet = workbook.Worksheets.Add("NewSheet");
                Console.WriteLine("Unexpectedly added a worksheet: " + newSheet.Name);
            }
            catch (Exception ex)
            {
                // Aspose.Cells throws an exception when the operation is not allowed
                Console.WriteLine("Failed to add worksheet as expected. Exception message:");
                Console.WriteLine(ex.Message);
            }

            // Save the protected workbook to disk
            string outputPath = "ProtectedWorkbook.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine("Protected workbook saved to: " + outputPath);

            // Reload the workbook to confirm the protection persists (ensure file exists)
            if (File.Exists(outputPath))
            {
                Workbook reloaded = new Workbook(outputPath);
                Console.WriteLine("Reloaded workbook protected with password? " + reloaded.IsWorkbookProtectedWithPassword);
            }
            else
            {
                Console.WriteLine("Error: Saved workbook file not found at " + outputPath);
            }
        }
        catch (Exception e)
        {
            Console.WriteLine("An unexpected error occurred: " + e.Message);
        }
    }
}
