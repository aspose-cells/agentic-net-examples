using System;
using Aspose.Cells;

namespace ProtectRowsExample
{
    // Alias to avoid ambiguity with System.Range
    using AsposeRange = Aspose.Cells.Range;

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // OPTIONAL: Fill some sample data for demonstration
                for (int row = 0; row < 30; row++)
                {
                    for (int col = 0; col < 5; col++)
                    {
                        sheet.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                    }
                }

                // ------------------------------------------------------------
                // Step 1: Unlock all cells in the worksheet (by default they are locked)
                // This allows us to lock only the rows we are interested in.
                // ------------------------------------------------------------
                Style unlockedStyle = workbook.CreateStyle();
                unlockedStyle.IsLocked = false;
                StyleFlag unlockedFlag = new StyleFlag { Locked = true };
                sheet.Cells.ApplyStyle(unlockedStyle, unlockedFlag);

                // ------------------------------------------------------------
                // Step 2: Create a range that covers rows 20 through 25 (0‑based index 19‑24)
                // We'll use column A as the start column and column Z as the end column
                // to ensure the range spans the whole row width.
                // ------------------------------------------------------------
                // "A20:Z25" covers rows 20‑25 completely.
                AsposeRange rowsRange = sheet.Cells.CreateRange("A20:Z25").EntireRow;

                // ------------------------------------------------------------
                // Step 3: Lock the selected rows.
                // ------------------------------------------------------------
                Style lockedStyle = workbook.CreateStyle();
                lockedStyle.IsLocked = true;
                StyleFlag lockedFlag = new StyleFlag { Locked = true };
                rowsRange.ApplyStyle(lockedStyle, lockedFlag);

                // ------------------------------------------------------------
                // Step 4: Protect the worksheet with a password.
                // This will enforce the lock on the rows while leaving other cells editable.
                // ------------------------------------------------------------
                string password = "StrongPassword123";
                // The Protect method requires the old password parameter; pass null or empty string if not changing it.
                sheet.Protect(ProtectionType.All, password, null);

                // Save the workbook
                string outputPath = "ProtectedRows.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Rows 20‑25 are locked and the worksheet is protected with the password.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}