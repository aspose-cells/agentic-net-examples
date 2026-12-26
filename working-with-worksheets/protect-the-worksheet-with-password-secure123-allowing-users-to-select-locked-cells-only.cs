using System;
using Aspose.Cells;

namespace ProtectWorksheetExample
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate some cells for demonstration
                worksheet.Cells["A1"].PutValue("Locked Cell");
                worksheet.Cells["B1"].PutValue("Unlocked Cell");

                // Lock cell A1
                Style lockedStyle = workbook.CreateStyle();
                lockedStyle.IsLocked = true;
                worksheet.Cells["A1"].SetStyle(lockedStyle);

                // Unlock cell B1
                Style unlockedStyle = workbook.CreateStyle();
                unlockedStyle.IsLocked = false;
                worksheet.Cells["B1"].SetStyle(unlockedStyle);

                // Protect the worksheet with a password.
                // The overload requires the old password; an empty string is used when there is no previous password.
                worksheet.Protect(ProtectionType.Contents, "Secure123", "");

                // Allow selection of locked cells only.
                worksheet.Protection.AllowSelectingLockedCell = true;
                worksheet.Protection.AllowSelectingUnlockedCell = false;

                // Save the workbook
                string outputPath = "ProtectedWorksheet.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Worksheet protected and saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}