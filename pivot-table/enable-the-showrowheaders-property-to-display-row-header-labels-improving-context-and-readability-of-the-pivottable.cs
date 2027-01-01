// Title: How to display custom row header captions in an Aspose.Cells PivotTable using C#
// Common Searches: C# Aspose.Cells set custom row header caption for pivot table | Enable row header labels in Excel pivot table with Aspose.Cells .NET | Aspose.Cells PivotTable RowHeaderCaption property example code | Refresh pivot cache after configuring row header caption in Aspose.Cells | Create a pivot table with classic behavior using Aspose.Cells C#
// Tags: Aspose.Cells pivot table row header caption | C# set RowHeaderCaption Aspose.Cells | Aspose.Cells refresh pivot cache | Aspose.Cells create pivot table non obsolete overload | Aspose.Cells pivot table style medium9

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace EnablePivotRowHeaders
{
    // The example creates a workbook, populates sample data, adds a pivot table with classic behavior using non‑obsolete overloads, assigns a custom RowHeaderCaption to show row header labels, applies a medium‑style theme, refreshes the pivot cache, calculates the data, and saves the file as an .xlsx workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate sample data for the pivot table.
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Year");
                sheet.Cells["C1"].PutValue("Sales");

                string[,] data = new string[,]
                {
                    { "Fruit", "2020", "150" },
                    { "Fruit", "2021", "200" },
                    { "Vegetable", "2020", "120" },
                    { "Vegetable", "2021", "180" },
                    { "Beverage", "2020", "90" },
                    { "Beverage", "2021", "130" }
                };

                for (int i = 0; i < data.GetLength(0); i++)
                {
                    sheet.Cells[i + 2, 0].PutValue(data[i, 0]);               // Category
                    sheet.Cells[i + 2, 1].PutValue(int.Parse(data[i, 1]));   // Year
                    sheet.Cells[i + 2, 2].PutValue(double.Parse(data[i, 2]));// Sales
                }

                // 3. Add a pivot table to the worksheet using the non‑obsolete overload.
                string sourceData = "=Sheet1!$A$1:$C$7";
                int destRow = 2;      // Row index for E3 (zero‑based)
                int destColumn = 4;   // Column index for E3 (zero‑based)

                PivotTableCreateOptions options = new PivotTableCreateOptions
                {
                    IsXlsClassic = true   // Preserve classic behavior
                };

                PivotTableCollection pivots = sheet.PivotTables;

                // The Add method with PivotTableCreateOptions returns a PivotTable directly.
                PivotTable pivot = pivots.Add(sourceData, destRow, destColumn, options);

                // 4. Configure the pivot fields.
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // 5. Enable row header labels by setting a custom caption.
                pivot.RowHeaderCaption = "Row Header";

                // 6. Optional styling and refresh.
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                // Refresh the pivot cache (new API) and calculate data.
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // 7. Save the workbook.
                string outFile = "PivotTable_WithRowHeaders.xlsx";
                workbook.Save(outFile);
                Console.WriteLine($"Workbook saved successfully to '{outFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
