// Title: Read the updated formula of Sheet2!E3 after deleting a row in Sheet1 with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# get formula of a cell after deleting rows in another worksheet | How to read updated cross‑sheet formula after removing a row with Aspose.Cells .NET | C# Aspose.Cells retrieve formula of Sheet2!E3 after first row deletion in Sheet1 | What happens to formulas referencing deleted rows in Aspose.Cells | Read formula string from cell after workbook.CalculateFormula in Aspose.Cells
// Tags: Aspose.Cells read cell formula C# | formula update after row deletion Aspose.Cells | cross‑sheet reference handling Aspose.Cells | C# delete rows and recalculate formulas Aspose.Cells | retrieve formula string after workbook calculation

using System;
using Aspose.Cells;

// The example creates a workbook with two worksheets, sets Sheet2!E3 to reference Sheet1!A1, deletes the first row of Sheet1 (shifting the referenced cell), then reads and prints the updated formula of Sheet2!E3, recalculates the workbook, and outputs the resulting value.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook and set up initial data and formula.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();

            // Ensure there are at least two worksheets.
            // The default workbook already contains one worksheet (index 0).
            // Add a second worksheet.
            int secondSheetIndex = workbook.Worksheets.Add();
            Worksheet sheet1 = workbook.Worksheets[0];
            Worksheet sheet2 = workbook.Worksheets[secondSheetIndex];

            // Name the worksheets for clarity (optional).
            sheet1.Name = "Sheet1";
            sheet2.Name = "Sheet2";

            // Put a value in Sheet1!A1 that will be referenced.
            sheet1.Cells["A1"].PutValue("OriginalValue");

            // In Sheet2 cell E3, set a formula that references Sheet1!A1.
            // The formula will be automatically parsed.
            sheet2.Cells["E3"].Formula = "=Sheet1!A1";

            // Verify the initial formula (should be "=Sheet1!A1").
            Console.WriteLine("Initial formula in Sheet2!E3: " + sheet2.Cells["E3"].Formula);

            // -----------------------------------------------------------------
            // 2. Delete the first row in the first worksheet.
            //    This operation will shift the referenced cell down, and the
            //    formula in Sheet2!E3 should be updated accordingly.
            // -----------------------------------------------------------------
            // Delete row 0 (the first row) and shift up the remaining rows.
            sheet1.Cells.DeleteRows(0, 1);

            // After deletion, the original A1 becomes A0? Actually rows are zero‑based.
            // Deleting the first row moves the former A2 to A1, so the original
            // reference now points to the new A1 (which was previously A2).
            // Since we only had data in A1, the reference will now point to an empty cell.

            // -----------------------------------------------------------------
            // 3. Read the formula of cell E3 in the second worksheet after deletion.
            // -----------------------------------------------------------------
            string updatedFormula = sheet2.Cells["E3"].Formula;

            Console.WriteLine("Formula in Sheet2!E3 after deleting row 1 of Sheet1: " + updatedFormula);

            // Optionally, you can also read the calculated value to see the effect.
            // Recalculate formulas to ensure the workbook reflects the latest state.
            workbook.CalculateFormula();
            Console.WriteLine("Calculated value in Sheet2!E3 after deletion: " + sheet2.Cells["E3"].StringValue);
        }
        catch (Exception ex)
        {
            // Any exception will be printed to the console – no failures are hidden.
            Console.WriteLine("An error occurred: " + ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}
