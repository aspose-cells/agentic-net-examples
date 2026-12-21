// Title: How to refresh a linked ListBox shape after modifying the source cell formula using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# update ListBox linked cell after formula change | Refresh linked shape selection after recalculating formulas in .NET | Change B1 formula and sync ListBox selection using Aspose.Cells | Programmatically recalculate workbook and update ListBox shape in C# | Aspose.Cells UpdateSelectedValue after modifying source cell formula
// Tags: Aspose.Cells UpdateSelectedValue usage | linked ListBox shape synchronization | recalculate workbook formulas Aspose.Cells | ListBox shape linked cell configuration | dynamic shape value refresh .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace UpdateLinkedShapeDemo
{
    // The example creates a workbook, fills A1:A5, links a ListBox shape to cell B1, calculates a SUM formula, updates the ListBox selection, then changes B1 to an AVERAGE formula, recalculates, refreshes the ListBox again, and saves the file as an XLSX.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // -----------------------------------------------------------------
                // 2. Populate source data (A1:A5) with sample numbers
                // -----------------------------------------------------------------
                for (int i = 0; i < 5; i++)
                {
                    cells[i, 0].PutValue(i + 1); // A1..A5 = 1,2,3,4,5
                }

                // -----------------------------------------------------------------
                // 3. Set a formula in B1 that sums the range A1:A5
                // -----------------------------------------------------------------
                cells["B1"].Formula = "=SUM(A1:A5)";

                // -----------------------------------------------------------------
                // 4. Add a ListBox shape and configure its input range and linked cell
                // -----------------------------------------------------------------
                // Parameters: upper left row, upper left column, lower right row, lower right column, width, height
                Shape listBoxShape = worksheet.Shapes.AddListBox(2, 0, 2, 0, 130, 130);
                // Input range for the list box (the items displayed)
                listBoxShape.SetInputRange("$A$1:$A$5", false, false);
                // Linked cell – the cell whose value determines the selected item
                listBoxShape.SetLinkedCell("$B$1", false, true);

                // -----------------------------------------------------------------
                // 5. Calculate formulas so that B1 contains the correct sum
                // -----------------------------------------------------------------
                workbook.CalculateFormula();

                // -----------------------------------------------------------------
                // 6. Update the ListBox selection based on the linked cell value
                // -----------------------------------------------------------------
                listBoxShape.UpdateSelectedValue();

                // Verify the selection (optional)
                ListBox listBox = (ListBox)listBoxShape;
                Console.WriteLine($"Initial linked cell value (B1): {cells["B1"].Value}");
                Console.WriteLine($"ListBox selected index after first update: {listBox.SelectedIndex}");

                // -----------------------------------------------------------------
                // 7. Change the formula in B1 to calculate the average instead of sum
                // -----------------------------------------------------------------
                cells["B1"].Formula = "=AVERAGE(A1:A5)";

                // Recalculate formulas after changing the formula
                workbook.CalculateFormula();

                // -----------------------------------------------------------------
                // 8. Update the ListBox selection again to reflect the new linked cell value
                // -----------------------------------------------------------------
                listBoxShape.UpdateSelectedValue();

                Console.WriteLine($"After formula change, linked cell value (B1): {cells["B1"].Value}");
                Console.WriteLine($"ListBox selected index after second update: {listBox.SelectedIndex}");

                // -----------------------------------------------------------------
                // 9. Save the workbook to verify the result
                // -----------------------------------------------------------------
                string outputPath = Path.Combine(Environment.CurrentDirectory, "LinkedShapeUpdateDemo.xlsx");
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
