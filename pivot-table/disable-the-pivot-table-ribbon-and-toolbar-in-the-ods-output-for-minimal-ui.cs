using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Ods;

namespace DisablePivotTableUIInOds
{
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
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // -----------------------------------------------------------------
                // 2. Populate sample data that will be used for the pivot table
                // -----------------------------------------------------------------
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Product");
                cells["C1"].PutValue("Sales");

                cells["A2"].PutValue("Fruit");
                cells["B2"].PutValue("Apple");
                cells["C2"].PutValue(1200);

                cells["A3"].PutValue("Fruit");
                cells["B3"].PutValue("Banana");
                cells["C3"].PutValue(850);

                cells["A4"].PutValue("Vegetable");
                cells["B4"].PutValue("Carrot");
                cells["C4"].PutValue(560);

                cells["A5"].PutValue("Vegetable");
                cells["B5"].PutValue("Broccoli");
                cells["C5"].PutValue(730);

                // -----------------------------------------------------------------
                // 3. Add a pivot table based on the data range
                // -----------------------------------------------------------------
                // Data source range: A1:C5
                // Destination top‑left cell for the pivot table: E3
                int pivotIndex = sheet.PivotTables.Add("=Sheet1!A1:C5", "E3", "PivotTable1");
                PivotTable pivot = sheet.PivotTables[pivotIndex];

                // Add fields to the pivot table
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Column, "Product");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // -----------------------------------------------------------------
                // 4. Disable UI elements related to the pivot table
                // -----------------------------------------------------------------
                // The EnableWizard property controls the visibility of the PivotTable
                // wizard (ribbon and toolbar) when the file is opened in a supporting UI.
                // Setting it to false removes those UI components from the saved file.
                pivot.EnableWizard = false;

                // -----------------------------------------------------------------
                // 5. Save the workbook as an ODS file
                // -----------------------------------------------------------------
                // OdsSaveOptions can be used for additional ODS‑specific settings.
                // Here we use the default options because the UI disabling is already
                // handled by the PivotTable.EnableWizard property.
                OdsSaveOptions odsOptions = new OdsSaveOptions();

                // Save to ODS format
                string outputPath = "PivotTable_MinimalUI.ods";
                workbook.Save(outputPath, odsOptions);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Pivot table UI (wizard, ribbon, toolbar) has been disabled.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the ODS file:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}