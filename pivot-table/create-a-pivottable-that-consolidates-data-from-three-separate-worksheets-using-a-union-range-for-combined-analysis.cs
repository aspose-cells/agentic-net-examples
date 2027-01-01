// Title: How to build a consolidated PivotTable from three worksheets using a union range in Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells create pivot table from multiple sheets using union range C# | consolidate data from several worksheets into one pivot table Aspose.Cells .NET | union source for pivot table Aspose.Cells example C# | add pivot table with union range across worksheets Aspose.Cells | Aspose.Cells pivot table style medium9 C# sample
// Tags: union-range pivot-table source Aspose.Cells | consolidated pivot table across worksheets C# | add pivot table to worksheet Aspose.Cells | pivot table style medium9 Aspose.Cells | populate sample data worksheet Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace ConsolidatedPivotDemo
{
    // The example creates a workbook with three worksheets containing identical sample data, defines a union range that merges the three tables, adds a PivotTable to the first sheet using this combined source, configures row, column, and data fields, applies the Medium9 style, refreshes and calculates the pivot data, and saves the result as ConsolidatedPivotDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -------------------------------------------------------------
                // 1. Create a new workbook and three worksheets with identical data
                // -------------------------------------------------------------
                Workbook workbook = new Workbook();

                Worksheet ws1 = workbook.Worksheets[0];
                ws1.Name = "Data1";
                Worksheet ws2 = workbook.Worksheets.Add("Data2");
                Worksheet ws3 = workbook.Worksheets.Add("Data3");

                PopulateSampleData(ws1);
                PopulateSampleData(ws2);
                PopulateSampleData(ws3);

                // -------------------------------------------------------------
                // 2. Create a consolidated PivotTable using a union range as source
                // -------------------------------------------------------------
                // Union range that combines the three data tables
                string unionSource = "Data1!A1:C9,Data2!A1:C9,Data3!A1:C9";

                // Add the pivot table to the first worksheet
                int pivotIndex = ws1.PivotTables.Add(unionSource, "E2", "ConsolidatedPivot");
                PivotTable pivot = ws1.PivotTables[pivotIndex];

                // -------------------------------------------------------------
                // 3. Configure the PivotTable fields
                // -------------------------------------------------------------
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Amount");
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                // Refresh and calculate the pivot data
                pivot.RefreshData();
                pivot.CalculateData();

                // -------------------------------------------------------------
                // 4. Save the workbook
                // -------------------------------------------------------------
                string outputPath = "ConsolidatedPivotDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the consolidated pivot table:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="sheet">Worksheet to populate.</param>
        private static void PopulateSampleData(Worksheet sheet)
        {
            Cells cells = sheet.Cells;

            // Header row
            cells["A1"].PutValue("Category");
            cells["B1"].PutValue("Year");
            cells["C1"].PutValue("Amount");

            // Sample rows
            string[] categories = { "Fruit", "Vegetable", "Beverage", "Snack" };
            int[] years = { 2020, 2021, 2022 };
            Random rnd = new Random();

            int row = 2; // 1‑based index
            foreach (string cat in categories)
            {
                foreach (int yr in years)
                {
                    cells[$"A{row}"].PutValue(cat);
                    cells[$"B{row}"].PutValue(yr);
                    cells[$"C{row}"].PutValue(rnd.Next(50, 200));
                    row++;
                }
            }
        }
    }
}
