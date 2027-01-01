// Title: Recalculate Aspose.Cells workbook formulas only after a designated cell value changes in C#
// Common Searches: How to update a SUM formula in Aspose.Cells only when cell B2 is modified (C#) | Aspose.Cells manual calculation mode example with cell‑specific trigger in .NET | C# code to recalculate workbook formulas after a single cell change using Aspose.Cells | Event‑driven formula refresh in Aspose.Cells based on specific cell value | Using Aspose.Cells to control when formulas are recalculated in a .NET workbook
// Tags: Aspose.Cells CalculateFormula API C# | conditional formula refresh Aspose.Cells | cell‑specific formula trigger Aspose.Cells | disable automatic formula evaluation Aspose.Cells | export workbook to Xlsx Aspose.Cells

using System;
using Aspose.Cells;

namespace AsposeCellsFormulaTriggerDemo
{
    // The example creates a workbook, switches to manual calculation mode, adds a SUM formula dependent on cell B2, changes non‑trigger cells without recalculating, updates B2, manually invokes CalculateFormula, and saves the file as an XLSX document.
    class Program
    {
        // Target cell that will drive recalculation (e.g., B2)
        private const int TriggerRow = 1;    // zero‑based index (row 2 in Excel)
        private const int TriggerColumn = 1; // zero‑based index (column B)

        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and obtain the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // -----------------------------------------------------------------
                // 2. Populate some sample data and a formula that depends on B2.
                // -----------------------------------------------------------------
                cells["A1"].PutValue("Item");
                cells["B1"].PutValue("Quantity");
                cells["A2"].PutValue("Apple");
                cells["B2"].PutValue(10);               // <-- this is the trigger cell
                cells["A3"].PutValue("Orange");
                cells["B3"].PutValue(20);

                // Formula that sums the quantity column; it will be recalculated only
                // when B2 changes.
                cells["B4"].Formula = "=SUM(B2:B3)";

                // -----------------------------------------------------------------
                // 3. Switch calculation mode to Manual so formulas are NOT
                //    recalculated automatically.
                // -----------------------------------------------------------------
                workbook.Settings.FormulaSettings.CalculationMode = CalcModeType.Manual;

                // -----------------------------------------------------------------
                // 4. Demonstrate the behavior:
                //    - Before changing B2, the formula result is stale.
                //    - After changing B2, we recalculate manually.
                // -----------------------------------------------------------------
                Console.WriteLine("Initial formula result (should be 30): " + cells["B4"].StringValue);

                // Change a non‑trigger cell – formula stays unchanged.
                cells["A3"].PutValue("Banana");
                Console.WriteLine("After changing A3 (no recalculation): " + cells["B4"].StringValue);

                // Change the trigger cell – manually recalculate.
                cells["B2"].PutValue(15);
                // Recalculate all formulas because the trigger cell changed.
                workbook.CalculateFormula();
                Console.WriteLine("After changing B2 (recalculated): " + cells["B4"].StringValue);

                // -----------------------------------------------------------------
                // 5. Save the workbook to verify the final values.
                // -----------------------------------------------------------------
                workbook.Save("FormulaTriggerDemo.xlsx", SaveFormat.Xlsx);
                Console.WriteLine("Workbook saved as FormulaTriggerDemo.xlsx");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
