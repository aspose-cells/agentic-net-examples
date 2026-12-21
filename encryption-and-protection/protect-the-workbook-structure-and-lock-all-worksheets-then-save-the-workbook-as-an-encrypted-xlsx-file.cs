// Title: How to protect workbook structure, lock every worksheet, and encrypt an XLSX file with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# protect workbook structure and encrypt XLSX with password | C# code to lock all worksheets and set opening password using Aspose.Cells | Save encrypted Excel file with workbook and sheet protection in .NET | Apply structure protection and worksheet protection in Aspose.Cells before saving | Set workbook opening password and protect sheets in Aspose.Cells for .NET
// Tags: workbook structure protection Aspose.Cells | worksheet password protection .NET | encrypted XLSX saving Aspose.Cells | Aspose.Cells opening password encryption | protect all sheets C# Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The example loads an existing XLSX or creates a new workbook, applies structure protection with a password, protects each worksheet with full protection and a password, sets an opening password to encrypt the file, and saves the result as an encrypted XLSX using Aspose.Cells for .NET.
class Program
{
    static void Main()
    {
        // Paths
        string inputPath = "input.xlsx";
        string outputPath = "protected_encrypted.xlsx";

        // Passwords
        string workbookStructurePassword = "WorkbookPass123";
        string worksheetPassword = "SheetPass123";
        string encryptionPassword = "EncryptPass123";

        // Load or create workbook
        Workbook workbook;
        if (File.Exists(inputPath))
        {
            Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
            workbook = new Workbook(inputPath);
        }
        else
        {
            Console.WriteLine("Input file not found. Creating a new workbook.");
            workbook = new Workbook();
            Worksheet ws0 = workbook.Worksheets[0];
            ws0.Name = "SampleSheet";
            ws0.Cells["A1"].PutValue("Hello");
            ws0.Cells["B1"].PutValue("World");
        }

        // Protect workbook structure (prevents adding/removing/reordering sheets)
        try
        {
            Console.WriteLine("Protecting workbook structure...");
            workbook.Protect(ProtectionType.Structure, workbookStructurePassword);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error protecting workbook structure: {ex.Message}");
        }

        // Protect each worksheet (locks cells, prevents editing)
        Console.WriteLine("Protecting all worksheets...");
        foreach (Worksheet sheet in workbook.Worksheets)
        {
            try
            {
                // Protect with all protection types and a password
                sheet.Protect(ProtectionType.All, worksheetPassword, null);
                Console.WriteLine($" - Worksheet \"{sheet.Name}\" protected.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error protecting worksheet \"{sheet.Name}\": {ex.Message}");
            }
        }

        // Encrypt the workbook by setting the opening password
        try
        {
            Console.WriteLine("Applying encryption password...");
            workbook.Settings.Password = encryptionPassword;
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error setting encryption password: {ex.Message}");
        }

        // Save the workbook as encrypted XLSX
        try
        {
            Console.WriteLine("Saving workbook as encrypted XLSX...");
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error saving encrypted workbook: {ex.Message}");
        }
    }
}
