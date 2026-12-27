using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet dataSheet = workbook.Worksheets[0];
                dataSheet.Name = "Data";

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

                // Add a new worksheet that will host the pivot table
                Worksheet pivotSheet = workbook.Worksheets.Add("PivotTable");

                // Create the pivot table
                // Source range: =Data!A1:C5
                // Destination top‑left cell: A3
                // Pivot table name: PivotTable1
                PivotTableCollection pivotTables = pivotSheet.PivotTables;
                int pivotIndex = pivotTables.Add("=Data!A1:C5", "A3", "PivotTable1");
                PivotTable pivot = pivotTables[pivotIndex];

                // Add fields to the pivot table
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Row, "Product");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // -----------------------------------------------------------------
                // Step 1: Apply the compact layout (non‑default)
                // -----------------------------------------------------------------
                pivot.ShowInCompactForm();

                // Refresh and calculate to reflect the layout change
                pivot.RefreshData();
                pivot.CalculateData();

                // -----------------------------------------------------------------
                // Step 2: Reset to the default report layout.
                // The default layout for a newly created pivot table is the outline form.
                // Calling ShowInOutlineForm restores this default behaviour.
                // -----------------------------------------------------------------
                pivot.ShowInOutlineForm();

                // Refresh and calculate again after resetting the layout
                pivot.RefreshData();
                pivot.CalculateData();

                // Save the workbook
                string outputPath = "PivotTableDefaultLayout.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the pivot table:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}