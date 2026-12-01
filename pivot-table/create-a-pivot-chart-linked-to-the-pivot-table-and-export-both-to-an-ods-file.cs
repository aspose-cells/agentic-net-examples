// Title: Create a linked pivot chart and export the workbook as ODS using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# create a pivot chart linked to an existing pivot table and save as ODS | How to export a workbook containing a pivot chart to ODS format with Aspose.Cells | Linking a chart to a pivot table in Aspose.Cells and generating an ODS file | C# code example for adding a column pivot chart and exporting to ODS using Aspose.Cells | Saving pivot table and pivot chart together in ODS with Aspose.Cells for .NET
// Tags: create linked pivot chart Aspose.Cells C# | export workbook to ODS Aspose.Cells | add column pivot chart Aspose.Cells | set Chart.PivotSource property Aspose.Cells | apply pivot table style Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Pivot;

namespace PivotChartToOdsDemo
{
    // Demonstrates building sample data, creating a pivot table, adding a column pivot chart linked via the Chart.PivotSource property, applying a style, and saving the workbook as an ODS file with Aspose.Cells for .NET.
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

                // -------------------------------------------------
                // 1. Fill sample data that will be used for the pivot
                // -------------------------------------------------
                cells["A1"].PutValue("Fruit");
                cells["B1"].PutValue("Year");
                cells["C1"].PutValue("Amount");

                string[] fruits = { "Apple", "Banana", "Cherry", "Apple", "Banana", "Cherry", "Apple", "Banana", "Cherry" };
                int[] years =   { 2020,   2020,   2020,   2021,   2021,   2021,   2022,   2022,   2022 };
                int[] amounts = { 50,    60,    70,    80,    90,    100,   110,   120,   130 };

                for (int i = 0; i < fruits.Length; i++)
                {
                    int row = i + 2; // data starts at row 2 (1‑based)
                    cells[$"A{row}"].PutValue(fruits[i]);
                    cells[$"B{row}"].PutValue(years[i]);
                    cells[$"C{row}"].PutValue(amounts[i]);
                }

                // -------------------------------------------------
                // 2. Create a PivotTable based on the data range
                // -------------------------------------------------
                string sourceDataRange = "=Sheet1!$A$1:$C$10";

                // Use the overload that accepts source range, destination cell and name
                PivotTableCollection pivots = sheet.PivotTables;
                int pivotIndex = pivots.Add(sourceDataRange, "E3", "FruitPivot");
                PivotTable pivot = pivots[pivotIndex];

                // Add fields to the pivot table
                pivot.AddFieldToArea(PivotFieldType.Row, "Fruit");
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Amount");

                // Apply a style
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                // Refresh the cache and calculate data (using correct API)
                pivot.RefreshData();
                pivot.CalculateData();

                // -------------------------------------------------
                // 3. Create a Pivot Chart linked to the PivotTable
                // -------------------------------------------------
                // Add a column chart positioned between rows 15‑30 and columns B‑I
                int chartIndex = sheet.Charts.Add(ChartType.Column, 15, 1, 30, 8);
                Chart chart = sheet.Charts[chartIndex];

                // Link the chart to the pivot table
                chart.PivotSource = pivot.Name; // setting PivotSource makes it a pivot chart

                // Optional title
                chart.Title.Text = "Fruit Sales by Year";

                // -------------------------------------------------
                // 4. Save the workbook as an ODS file
                // -------------------------------------------------
                string outputPath = "PivotChartDemo.ods";
                workbook.Save(outputPath, SaveFormat.Ods);

                Console.WriteLine($"Workbook with pivot table and linked pivot chart saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
