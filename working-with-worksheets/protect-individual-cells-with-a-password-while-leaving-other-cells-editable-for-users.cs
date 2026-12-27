using System;
using System.IO;
using Aspose.Cells;

namespace ProtectIndividualCells
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the input workbook (if you have an existing file, set the path accordingly)
                // If the file does not exist, a new workbook will be created.
                string inputPath = "input.xlsx";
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
                }

                // Get the first worksheet
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // -------------------------------------------------
                // Sample data – you can replace this with your own logic
                // -------------------------------------------------
                cells["A1"].PutValue("Locked Cell");
                cells["B1"].PutValue("Editable Cell");
                cells["A2"].PutValue("Locked Cell 2");
                cells["B2"].PutValue("Editable Cell 2");
                cells["C1"].PutValue("Always Editable (will be unlocked later)");
                cells["C2"].PutValue("Always Editable (will be unlocked later)");

                // -------------------------------------------------
                // 1. Mark specific cells as editable (unlock them)
                // -------------------------------------------------
                // Define the range that should stay editable after protection
                // Example: cells B1:B2 and C1:C2
                string[] editableAddresses = { "B1", "B2", "C1", "C2" };
                foreach (string address in editableAddresses)
                {
                    Cell cell = cells[address];
                    Style style = cell.GetStyle();
                    style.IsLocked = false; // Unlock this cell
                    cell.SetStyle(style);
                }

                // -------------------------------------------------
                // 2. (Optional) Explicitly lock cells you want to protect
                // -------------------------------------------------
                // By default, all cells are locked (IsLocked = true). 
                // If you need to ensure a cell is locked, set it explicitly:
                string[] lockedAddresses = { "A1", "A2" };
                foreach (string address in lockedAddresses)
                {
                    Cell cell = cells[address];
                    Style style = cell.GetStyle();
                    style.IsLocked = true; // Ensure this cell is locked
                    cell.SetStyle(style);
                }

                // -------------------------------------------------
                // 3. Protect the worksheet with a password
                // -------------------------------------------------
                string password = "MySecretPassword123";
                // The Protect method requires the old password parameter; pass null when not needed.
                sheet.Protect(ProtectionType.All, password, null);
                Console.WriteLine($"Worksheet protected with password \"{password}\".");

                // -------------------------------------------------
                // 4. Save the workbook
                // -------------------------------------------------
                string outputPath = "ProtectedCells.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");

                // -------------------------------------------------
                // 5. Demonstrate that protection works (optional)
                // -------------------------------------------------
                // Attempt to modify a locked cell programmatically – this will succeed because
                // protection is a UI feature; however, when opened in Excel the cell will be read‑only.
                cells["A1"].PutValue("Attempted Change (will be blocked in Excel)");
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine("Demo modification written (will be blocked when the file is opened in Excel).");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}