using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookStructureProtectionDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output workbook
            const string outputPath = "ProtectedStructure.xlsx";

            // Password used to protect the workbook structure
            const string workbookPassword = "Secret123";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a new workbook with two worksheets
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();

                // Rename default sheet to "LockedSheet"
                Worksheet lockedSheet = workbook.Worksheets[0];
                lockedSheet.Name = "LockedSheet";

                // Add a second sheet named "UnlockedSheet"
                int unlockedSheetIndex = workbook.Worksheets.Add();
                Worksheet unlockedSheet = workbook.Worksheets[unlockedSheetIndex];
                unlockedSheet.Name = "UnlockedSheet";

                // ------------------------------------------------------------
                // 2. Populate some data in both sheets
                // ------------------------------------------------------------
                lockedSheet.Cells["A1"].PutValue("This sheet is locked (structure only).");
                unlockedSheet.Cells["A1"].PutValue("This sheet is unlocked – users can edit cells.");

                // ------------------------------------------------------------
                // 3. Ensure cells on the unlocked sheet are not locked.
                //    (Lock flag matters only when the worksheet itself is protected,
                //     but we set it for completeness.)
                // ------------------------------------------------------------
                Style unlockedStyle = workbook.CreateStyle();
                unlockedStyle.IsLocked = false; // Cells can be edited when sheet is protected
                StyleFlag unlockedFlag = new StyleFlag { Locked = true };
                unlockedSheet.Cells.CreateRange("A1:XFD1048576").ApplyStyle(unlockedStyle, unlockedFlag);

                // ------------------------------------------------------------
                // 4. Protect the workbook structure.
                //    This prevents adding, deleting, renaming, or moving worksheets.
                //    Cell editing is unaffected because we are not protecting individual worksheets.
                // ------------------------------------------------------------
                workbook.Protect(ProtectionType.Structure, workbookPassword);

                // ------------------------------------------------------------
                // 5. Save the workbook
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
                Console.WriteLine($"Workbook structure is protected with password: '{workbookPassword}'.");
                Console.WriteLine("Users can edit cell contents on the 'UnlockedSheet'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
            }
        }
    }
}