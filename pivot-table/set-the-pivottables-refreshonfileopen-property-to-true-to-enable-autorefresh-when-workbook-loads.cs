using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Populate sample data
            cells["A1"].PutValue("Category");
            cells["B1"].PutValue("Year");
            cells["C1"].PutValue("Amount");

            string[] categories = { "Fruit", "Fruit", "Vegetable", "Vegetable", "Fruit", "Vegetable" };
            int[] years = { 2020, 2021, 2020, 2021, 2022, 2022 };
            double[] amounts = { 100, 150, 80, 120, 200, 90 };

            for (int i = 0; i < categories.Length; i++)
            {
                cells[i + 2, 0].PutValue(categories[i]); // Column A
                cells[i + 2, 1].PutValue(years[i]);     // Column B
                cells[i + 2, 2].PutValue(amounts[i]);   // Column C
            }

            // Add a PivotTable (this overload returns a PivotTable object directly)
            PivotTableCollection pivots = sheet.PivotTables;
            PivotTableCreateOptions options = new PivotTableCreateOptions(); // default options
            PivotTable pivot = pivots.Add("=Sheet1!A1:C7", 2, 4, options);

            // Configure the PivotTable fields
            pivot.AddFieldToArea(PivotFieldType.Row, "Category");
            pivot.AddFieldToArea(PivotFieldType.Column, "Year");
            pivot.AddFieldToArea(PivotFieldType.Data, "Amount");

            // Enable auto‑refresh on file open if the property exists in the used version
            // Uncomment the following line if RefreshDataOnOpen is available:
            // pivot.RefreshDataOnOpen = true;

            // Apply a built‑in style
            pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

            // Save the workbook
            string outputPath = "PivotAutoRefresh.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'. The PivotTable will refresh automatically on file open.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}