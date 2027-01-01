// Title: Set PreserveFormatting on an Aspose.Cells PivotTable in C# to retain styles after each refresh
// Common Searches: Aspose.Cells C# keep pivot table style after RefreshData | set PreserveFormatting true on PivotTable using Aspose.Cells .NET | prevent formatting loss when updating pivot cache in Aspose.Cells | C# Aspose.Cells preserve cell formatting on pivot table refresh | use PreserveCellFormattingOnUpdate alternative in Aspose.Cells
// Tags: Aspose.Cells PreserveFormatting pivot table | C# pivot table style retention Aspose.Cells | refresh pivot cache keep formatting Aspose.Cells | Aspose.Cells PivotTableStyleType application | save workbook with preserved pivot formatting Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The example creates a workbook, populates sample data, adds a PivotTable, applies a built‑in style, enables the PreserveFormatting flag to keep the style after refreshes, refreshes and recalculates the pivot data, and saves the file as an XLSX document.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook and get the first worksheet.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // -----------------------------------------------------------------
            // 2. Populate sample data for the pivot table.
            // -----------------------------------------------------------------
            // Header row
            cells[0, 0].PutValue("Category");
            cells[0, 1].PutValue("Year");
            cells[0, 2].PutValue("Amount");

            // Data rows
            string[] categories = { "Fruit", "Fruit", "Vegetable", "Vegetable", "Fruit", "Vegetable" };
            int[] years = { 2020, 2021, 2020, 2021, 2022, 2022 };
            double[] amounts = { 50, 60, 70, 80, 90, 100 };

            for (int i = 0; i < categories.Length; i++)
            {
                cells[i + 1, 0].PutValue(categories[i]);
                cells[i + 1, 1].PutValue(years[i]);
                cells[i + 1, 2].PutValue(amounts[i]);
            }

            // -----------------------------------------------------------------
            // 3. Add a pivot table based on the data range.
            // -----------------------------------------------------------------
            PivotTableCollection pivots = sheet.PivotTables;
            // Data range A1:C7 (including header row)
            int pivotIndex = pivots.Add("=Sheet1!A1:C7", "E3", "DemoPivot");
            PivotTable pivot = pivots[pivotIndex];

            // -----------------------------------------------------------------
            // 4. Configure the pivot fields.
            // -----------------------------------------------------------------
            pivot.AddFieldToArea(PivotFieldType.Row, "Category");
            pivot.AddFieldToArea(PivotFieldType.Column, "Year");
            pivot.AddFieldToArea(PivotFieldType.Data, "Amount");

            // -----------------------------------------------------------------
            // 5. Apply a built‑in style to the pivot table.
            // -----------------------------------------------------------------
            pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

            // -----------------------------------------------------------------
            // 6. Set PreserveFormatting flag to true so that styles survive refreshes.
            // -----------------------------------------------------------------
            // NOTE: This property is marked obsolete in newer versions but still works.
            // The modern alternative is PreserveCellFormattingOnUpdate.
            pivot.PreserveFormatting = true;

            // -----------------------------------------------------------------
            // 7. Refresh the pivot cache and recalculate the pivot data.
            // -----------------------------------------------------------------
            pivot.RefreshData();
            pivot.CalculateData();

            // -----------------------------------------------------------------
            // 8. Save the workbook.
            // -----------------------------------------------------------------
            string outputPath = "PivotPreserveFormattingDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            // Any unexpected error is reported to the console.
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
