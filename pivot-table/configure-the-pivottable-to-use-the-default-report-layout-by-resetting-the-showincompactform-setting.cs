// Title: Reset an Aspose.Cells PivotTable to the default Outline layout using ShowInOutlineForm in C#
// Common Searches: Aspose.Cells C# reset pivot table layout to outline form | ShowInOutlineForm method example for Aspose.Cells PivotTable | Change pivot table from compact to default layout using Aspose.Cells .NET | How to restore default report layout of a PivotTable with Aspose.Cells | C# code to switch Aspose.Cells pivot table layout back to outline
// Tags: Aspose.Cells ShowInOutlineForm usage | reset pivot table layout Aspose.Cells .NET | pivot table outline form layout C# | compact to outline layout Aspose.Cells | Aspose.Cells pivot table default layout example

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotTableLayoutResetDemo
{
    // The sample creates a workbook, adds sample data, builds a PivotTable, applies the compact layout with ShowInCompactForm, then restores the default Outline layout using ShowInOutlineForm, refreshes and recalculates the PivotTable, and saves the file as PivotTable_DefaultLayout.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet (source data)
                Workbook workbook = new Workbook();
                Worksheet dataSheet = workbook.Worksheets[0];
                dataSheet.Name = "SourceData";

                // Populate sample data for the pivot table
                // Header row
                dataSheet.Cells["A1"].PutValue("Category");
                dataSheet.Cells["B1"].PutValue("Product");
                dataSheet.Cells["C1"].PutValue("Sales");

                // Data rows
                dataSheet.Cells["A2"].PutValue("Electronics");
                dataSheet.Cells["B2"].PutValue("Laptop");
                dataSheet.Cells["C2"].PutValue(1200);

                dataSheet.Cells["A3"].PutValue("Electronics");
                dataSheet.Cells["B3"].PutValue("Phone");
                dataSheet.Cells["C3"].PutValue(800);

                dataSheet.Cells["A4"].PutValue("Furniture");
                dataSheet.Cells["B4"].PutValue("Chair");
                dataSheet.Cells["C4"].PutValue(150);

                dataSheet.Cells["A5"].PutValue("Furniture");
                dataSheet.Cells["B5"].PutValue("Table");
                dataSheet.Cells["C5"].PutValue(300);

                // Add a new worksheet that will contain the pivot table
                Worksheet pivotSheet = workbook.Worksheets.Add("PivotReport");

                // Create the pivot table
                // Source range: =SourceData!A1:C5
                // Destination cell: A3 in the pivot sheet
                // Pivot table name: "DemoPivot"
                PivotTableCollection pivotTables = pivotSheet.PivotTables;
                int pivotIndex = pivotTables.Add(
                    "=SourceData!A1:C5",   // source data range
                    "A3",                  // destination cell
                    "DemoPivot");          // pivot table name

                PivotTable pivot = pivotTables[pivotIndex];

                // Add fields to the pivot table
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Row, "Product");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // -----------------------------------------------------------------
                // Step 1: Apply Compact Form (non‑default layout) to demonstrate change
                // -----------------------------------------------------------------
                pivot.ShowInCompactForm(); // Pivot now uses compact layout

                // Refresh and calculate after applying compact form
                pivot.RefreshData();
                pivot.CalculateData();

                // -----------------------------------------------------------------
                // Step 2: Reset to the default report layout.
                // The default layout for a newly created PivotTable is Outline Form.
                // Calling ShowInOutlineForm restores this default layout.
                // -----------------------------------------------------------------
                pivot.ShowInOutlineForm(); // Reset to default (outline) layout

                // Refresh and calculate again after resetting layout
                pivot.RefreshData();
                pivot.CalculateData();

                // Save the workbook to a file
                string outputPath = "PivotTable_DefaultLayout.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("PivotTable layout was first set to Compact Form and then reset to the default Outline Form.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
