using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet and give it a name
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "ProtectedSheet";

            // Populate some cells
            sheet.Cells["A1"].PutValue("Locked Cell");
            sheet.Cells["B1"].PutValue("Unlocked Cell");

            // Ensure A1 is locked (default) and B1 is unlocked
            Style lockedStyle = workbook.CreateStyle();
            lockedStyle.IsLocked = true;
            sheet.Cells["A1"].SetStyle(lockedStyle);

            Style unlockedStyle = workbook.CreateStyle();
            unlockedStyle.IsLocked = false;
            sheet.Cells["B1"].SetStyle(unlockedStyle);

            // Protect the worksheet with a password
            string password = "Secret123";
            sheet.Protect(ProtectionType.All);               // Enable protection
            sheet.Protection.Password = password;            // Set the password

            // The following properties are not available in older Aspose.Cells versions.
            // If your version supports them, you can uncomment and use them to allow
            // selection of locked cells only.
            // sheet.Protection.AllowSelectLockedCells = true;
            // sheet.Protection.AllowSelectUnlockedCells = false;

            // Determine output path and ensure the directory exists
            string outputPath = "ProtectedWorksheet.xlsx";
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
            if (!Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the workbook
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}