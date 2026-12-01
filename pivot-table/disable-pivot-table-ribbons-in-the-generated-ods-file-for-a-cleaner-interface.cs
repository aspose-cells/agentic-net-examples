// Title: How to disable the PivotTable wizard ribbon in an ODS file using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells hide pivot table wizard ribbon when exporting to ODS | remove pivot table UI elements in ODS output with Aspose.Cells | turn off pivot table wizard in generated ODS spreadsheet using Aspose.Cells .NET | Aspose.Cells ODS export without pivot table wizard interface | disable pivot table wizard for ODS files in C# code
// Tags: Aspose.Cells disable pivot wizard | ODS pivot table ribbon removal | C# hide pivot UI Aspose.Cells | pivot table style without wizard ODS | generate ODS without UI ribbons Aspose

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace DisablePivotTableRibbonsOds
{
    // The example creates a workbook, adds sample data, builds a pivot table, disables the PivotTable wizard ribbon by setting EnableWizard to false, applies a built‑in style, and saves the result as an ODS file, producing a cleaner spreadsheet without the pivot UI.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate sample data for the pivot table
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Item");
                cells["C1"].PutValue("Quantity");

                cells["A2"].PutValue("Fruit");
                cells["B2"].PutValue("Apple");
                cells["C2"].PutValue(120);

                cells["A3"].PutValue("Fruit");
                cells["B3"].PutValue("Banana");
                cells["C3"].PutValue(85);

                cells["A4"].PutValue("Vegetable");
                cells["B4"].PutValue("Carrot");
                cells["C4"].PutValue(60);

                cells["A5"].PutValue("Vegetable");
                cells["B5"].PutValue("Tomato");
                cells["C5"].PutValue(95);

                // Add a pivot table based on the data range A1:C5
                // Destination top‑left cell is E3 and the pivot table name is "PivotTable1"
                int pivotIndex = sheet.PivotTables.Add("=Sheet1!A1:C5", "E3", "PivotTable1");
                PivotTable pivot = sheet.PivotTables[pivotIndex];

                // Configure the pivot table fields
                // Row field: Category
                // Column field: Item
                // Data field: Quantity (Sum)
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Column, "Item");
                pivot.AddFieldToArea(PivotFieldType.Data, "Quantity");

                // Disable the PivotTable wizard (ribbon UI) for a cleaner ODS output
                pivot.EnableWizard = false;

                // Optionally, apply a built‑in style to keep the appearance tidy
                pivot.PivotTableStyleName = "PivotStyleLight16";

                // Save the workbook as an ODS file
                string outputPath = "PivotTable_NoRibbons.ods";
                workbook.Save(outputPath, SaveFormat.Ods);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
