// Title: Create a PivotTable with a custom Percent‑of‑Total calculated field using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# add calculated field Percent of Total to PivotTable | how to display grand total percentage in a PivotTable with Aspose.Cells | set percentage number format for calculated pivot field in C# Aspose.Cells | refresh and calculate PivotTable after adding custom field using Aspose.Cells | create PivotTable from range and add custom formula Amount/GrandTotal in .NET
// Tags: custom calculated field in Aspose.Cells PivotTable | percentage of total pivot field Aspose.Cells | pivot field number format percentage Aspose.Cells | refresh calculate pivot Aspose.Cells C# | create pivot table from worksheet range Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The example creates a workbook, populates it with Category and Amount data, builds a PivotTable on that range, adds a custom calculated field named "Percent of Total" using the formula Amount/GrandTotal, formats the field as a percentage, refreshes and calculates the PivotTable, and saves the file as PivotWithPercentage.xlsx.
class Program
{
    static void Main()
    {
        // --------------------------- 1. Create a workbook and fill it with sample data ---------------------------
        Workbook workbook = new Workbook();
        Worksheet sheet = workbook.Worksheets[0];
        Cells cells = sheet.Cells;

        // Header
        cells["A1"].PutValue("Category");
        cells["B1"].PutValue("Amount");

        // Sample rows
        string[] categories = { "A", "B", "A", "B", "C" };
        double[] amounts = { 100, 200, 150, 250, 300 };

        for (int i = 0; i < categories.Length; i++)
        {
            cells[i + 2, 0].PutValue(categories[i]);   // Column A (Category)
            cells[i + 2, 1].PutValue(amounts[i]);     // Column B (Amount)
        }

        // --------------------------- 2. Create a PivotTable ----------------------------------------------------
        PivotTableCollection pivotTables = sheet.PivotTables;
        // Source range = A1:B6 (including header)
        int pivotIndex = pivotTables.Add("=Sheet1!A1:B6", "D2", "SalesPivot");
        PivotTable pivot = pivotTables[pivotIndex];

        // Add Row field (Category) and Data field (Amount)
        pivot.AddFieldToArea(PivotFieldType.Row, "Category");
        pivot.AddFieldToArea(PivotFieldType.Data, "Amount");

        // --------------------------- 3. Add a custom calculated field (Percent of Total) --------------------
        // The formula uses the source field name "Amount" and the built‑in field "GrandTotal".
        // Aspose.Cells expects the formula in the same syntax as Excel.
        // Example formula: Amount/GrandTotal
        pivot.AddCalculatedField("Percent of Total", "Amount/GrandTotal");

        // The newly added calculated field appears as the last data field.
        // Set its number format to Percentage (built‑in format index 10).
        int calculatedFieldPosition = pivot.DataFields.Count - 1; // zero‑based index
        pivot.DataFields[calculatedFieldPosition].Number = 10;   // 10 = Percentage format

        // --------------------------- 4. Refresh and calculate the PivotTable ---------------------------------
        pivot.RefreshData();
        pivot.CalculateData();

        // --------------------------- 5. Save the workbook ----------------------------------------------------
        string outputPath = "PivotWithPercentage.xlsx";
        workbook.Save(outputPath, SaveFormat.Xlsx);
        Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
    }
}
