using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

class Program
{
    static void Main()
    {
        const string sourceFile = "input.xlsx";
        const string resultFile = "output.xlsx";

        try
        {
            // ------------------------------------------------------------
            // 1. Load existing workbook or create a new one with sample data
            // ------------------------------------------------------------
            Workbook workbook;
            Worksheet sheet;

            if (File.Exists(sourceFile))
            {
                workbook = new Workbook(sourceFile);
                sheet = workbook.Worksheets[0];
            }
            else
            {
                workbook = new Workbook();
                sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Sample data: Category, Item, Amount
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Item");
                cells["C1"].PutValue("Amount");

                cells["A2"].PutValue("Fruit");
                cells["B2"].PutValue("Apple");
                cells["C2"].PutValue(120);

                cells["A3"].PutValue("Fruit");
                cells["B3"].PutValue("Banana");
                cells["C3"].PutValue(0); // Zero value – should be hidden

                cells["A4"].PutValue("Vegetable");
                cells["B4"].PutValue("Carrot");
                cells["C4"].PutValue(80);

                cells["A5"].PutValue("Vegetable");
                cells["B5"].PutValue("Potato");
                cells["C5"].PutValue(0); // Zero value – should be hidden

                // Save the source file for reference (optional)
                workbook.Save(sourceFile);
            }

            // ------------------------------------------------------------
            // 2. Create a PivotTable based on the data range
            // ------------------------------------------------------------
            string sourceRange = "=Sheet1!A1:C5";
            int destRow = 2; // zero‑based index for row 3 (E3)
            int destCol = 4; // zero‑based index for column E

            // Create options for the new pivot table
            PivotTableCreateOptions options = new PivotTableCreateOptions
            {
                // Preserve classic layout to keep compatibility with older Excel versions
                IsXlsClassic = true
            };

            // Add the pivot table and obtain the instance directly
            PivotTableCollection pivots = sheet.PivotTables;
            PivotTable pivot = pivots.Add(sourceRange, destRow, destCol, options);

            // Add fields to the pivot table
            pivot.AddFieldToArea(PivotFieldType.Row, "Category");
            pivot.AddFieldToArea(PivotFieldType.Column, "Item");
            pivot.AddFieldToArea(PivotFieldType.Data, "Amount");

            // Optional: set a style for better readability
            pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

            // ------------------------------------------------------------
            // 3. Refresh and calculate the pivot data
            // ------------------------------------------------------------
            pivot.RefreshData();
            pivot.CalculateData();

            // ------------------------------------------------------------
            // 4. Hide rows whose aggregated value is zero
            // ------------------------------------------------------------
            PivotField rowField = pivot.RowFields[0];
            string dataFieldName = "Amount";

            for (int i = 0; i < rowField.PivotItems.Count; i++)
            {
                PivotItem item = rowField.PivotItems[i];

                // Retrieve the aggregated value for this row item.
                // PivotItem.Value holds the summarized value for the data field.
                object rawValue = item.Value;

                double value = 0.0;
                if (rawValue != null && double.TryParse(rawValue.ToString(), out double parsed))
                    value = parsed;

                // Hide the item if the aggregated value is (near) zero.
                if (Math.Abs(value) < 0.000001)
                    item.IsHidden = true;
            }

            // ------------------------------------------------------------
            // 5. Save the workbook with the hidden‑zero rows pivot table
            // ------------------------------------------------------------
            workbook.Save(resultFile, SaveFormat.Xlsx);
            Console.WriteLine($"Pivot table created and zero‑value rows hidden. Output saved to '{resultFile}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}