// Title: Ensuring WorkbookDesigner.UpdateReference is true before deleting a worksheet to preserve formulas with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set WorkbookDesigner.UpdateReference before removing a sheet | how to keep Excel formulas valid after deleting a worksheet using Aspose.Cells | C# example for deleting a worksheet while updating references with Aspose.Cells | prevent broken references when removing a sheet in Aspose.Cells .NET | WorkbookDesigner.UpdateReference usage for sheet deletion in Aspose.Cells
// Tags: WorkbookDesigner.UpdateReference usage | delete worksheet with updated references Aspose.Cells | preserve formula references after sheet removal C# | Aspose.Cells recalculate formulas after sheet deletion | C# Aspose.Cells worksheet deletion reference update

using System;
using Aspose.Cells;

// The sample creates a workbook with two sheets, enables WorkbookDesigner.UpdateReference, verifies the flag, deletes the first worksheet, recalculates formulas to reflect the changed references, saves the workbook, and outputs the updated formula result.
class Program
{
    static void Main()
    {
        // Path to the output file
        const string outputPath = "DeletedSheetWithUpdatedReferences.xlsx";

        // ------------------------------------------------------------
        // 1. Create a sample workbook with two worksheets and a formula
        // ------------------------------------------------------------
        Workbook workbook = new Workbook();
        Worksheet sheet1 = workbook.Worksheets[0];
        sheet1.Name = "DataSheet";

        // Populate DataSheet with some data
        sheet1.Cells["A1"].PutValue("Item");
        sheet1.Cells["B1"].PutValue("Price");
        sheet1.Cells["A2"].PutValue("Apple");
        sheet1.Cells["B2"].PutValue(2.5);
        sheet1.Cells["A3"].PutValue("Orange");
        sheet1.Cells["B3"].PutValue(1.8);

        // Add a second sheet that contains a formula referencing DataSheet
        Worksheet sheet2 = workbook.Worksheets.Add("Summary");
        sheet2.Cells["A1"].PutValue("Total Price");
        // Formula sums the Price column from DataSheet
        sheet2.Cells["B1"].Formula = "=SUM(DataSheet!B2:B3)";

        // ------------------------------------------------------------
        // 2. Use WorkbookDesigner to control reference updating
        // ------------------------------------------------------------
        WorkbookDesigner designer = new WorkbookDesigner
        {
            Workbook = workbook,
            // IMPORTANT: Ensure UpdateReference is true before any deletion
            UpdateReference = true
        };

        // Verify the property before proceeding
        if (!designer.UpdateReference)
        {
            Console.WriteLine("Error: WorkbookDesigner.UpdateReference must be set to true before deletion.");
            return;
        }
        else
        {
            Console.WriteLine("Verified: WorkbookDesigner.UpdateReference is true.");
        }

        // ------------------------------------------------------------
        // 3. Perform the deletion (remove the DataSheet)
        // ------------------------------------------------------------
        try
        {
            // Delete the first worksheet (index 0)
            designer.Workbook.Worksheets.RemoveAt(0);
            Console.WriteLine("Worksheet 'DataSheet' deleted successfully.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Deletion failed: {ex.Message}");
            return;
        }

        // ------------------------------------------------------------
        // 4. Recalculate formulas to reflect the updated references
        // ------------------------------------------------------------
        try
        {
            designer.Workbook.CalculateFormula();
            Console.WriteLine("Formulas recalculated.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Formula recalculation failed: {ex.Message}");
        }

        // ------------------------------------------------------------
        // 5. Save the workbook and display the result of the formula
        // ------------------------------------------------------------
        try
        {
            designer.Workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Saving failed: {ex.Message}");
        }

        // Show the value of the formula cell after deletion
        try
        {
            var result = sheet2.Cells["B1"].Value;
            Console.WriteLine($"Result of formula in Summary!B1 after deletion: {result}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Unable to read formula result: {ex.Message}");
        }
    }
}
