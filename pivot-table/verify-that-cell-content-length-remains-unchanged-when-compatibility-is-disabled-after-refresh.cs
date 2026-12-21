// Title: Verify that a cell's string length stays unchanged after disabling CheckCompatibility following CalculateFormula in Aspose.Cells for .NET
// Common Searches: Aspose.Cells verify cell text length after turning off CheckCompatibility | C# calculate formulas without altering long string values in an Excel workbook | How to keep cell content length constant when disabling compatibility mode in Aspose.Cells | Aspose.Cells .NET ensure long text in a cell is not truncated after CalculateFormula | Test cell string length before and after disabling CheckCompatibility in Aspose.Cells
// Tags: CheckCompatibility impact on cell string length | CalculateFormula long text preservation | disable CheckCompatibility after workbook calculation | cell string length verification Aspose.Cells | Aspose.Cells compatibility mode handling for long strings

using System;
using Aspose.Cells;

namespace VerifyCellContentLength
{
    // The example creates a workbook, writes a 150‑character string to cell A1, records its length, enables compatibility mode, runs CalculateFormula, records the length again, disables compatibility mode, reads the length a third time, and confirms that all three lengths are identical, demonstrating that disabling CheckCompatibility does not alter cell content length.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // 1. Create a new workbook and obtain the first worksheet.
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // ------------------------------------------------------------
                // 2. Insert a long string into cell A1.
                // ------------------------------------------------------------
                string longText = new string('X', 150); // 150 characters
                cells["A1"].PutValue(longText);

                // Record the original length of the cell's string value.
                int lengthBeforeRefresh = cells["A1"].StringValue.Length;
                Console.WriteLine($"Length before any refresh: {lengthBeforeRefresh}");

                // ------------------------------------------------------------
                // 3. Ensure compatibility mode is enabled (default is true).
                // ------------------------------------------------------------
                workbook.Settings.CheckCompatibility = true;

                // ------------------------------------------------------------
                // 4. Perform a refresh operation.
                //    In Aspose.Cells the typical "refresh" is a calculation pass.
                // ------------------------------------------------------------
                workbook.CalculateFormula();

                // Length after the refresh while compatibility is still enabled.
                int lengthAfterRefresh = cells["A1"].StringValue.Length;
                Console.WriteLine($"Length after refresh (compatibility enabled): {lengthAfterRefresh}");

                // ------------------------------------------------------------
                // 5. Disable compatibility mode after the refresh.
                // ------------------------------------------------------------
                workbook.Settings.CheckCompatibility = false;

                // No additional calculation is required; we just read the cell again.
                int lengthAfterDisable = cells["A1"].StringValue.Length;
                Console.WriteLine($"Length after disabling compatibility: {lengthAfterDisable}");

                // ------------------------------------------------------------
                // 6. Verify that the length has not changed.
                // ------------------------------------------------------------
                bool unchanged = lengthBeforeRefresh == lengthAfterRefresh &&
                                 lengthAfterRefresh == lengthAfterDisable;

                if (unchanged)
                {
                    Console.WriteLine("SUCCESS: Cell content length remains unchanged after disabling compatibility.");
                }
                else
                {
                    Console.WriteLine("FAILURE: Cell content length changed.");
                    Console.WriteLine($"Lengths -> Before: {lengthBeforeRefresh}, After Refresh: {lengthAfterRefresh}, After Disable: {lengthAfterDisable}");
                }

                // ------------------------------------------------------------
                // 7. (Optional) Save the workbook for manual inspection.
                // ------------------------------------------------------------
                string outPath = "VerifyCellContentLength_Output.xlsx";
                workbook.Save(outPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to: {outPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
