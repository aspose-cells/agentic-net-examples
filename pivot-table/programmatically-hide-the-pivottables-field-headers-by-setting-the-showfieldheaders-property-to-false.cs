using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace HidePivotTableFieldHeaders
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook.
                using (Workbook workbook = new Workbook())
                {
                    // Access the first worksheet.
                    Worksheet sheet = workbook.Worksheets[0];
                    Cells cells = sheet.Cells;

                    // Populate sample data for the pivot table.
                    cells["A1"].PutValue("Fruit");
                    cells["B1"].PutValue("Year");
                    cells["C1"].PutValue("Amount");

                    string[] fruits = { "Grape", "Blueberry", "Kiwi", "Cherry" };
                    int[] years = { 2020, 2021 };
                    int amount = 50;

                    int row = 2;
                    foreach (int y in years)
                    {
                        foreach (string f in fruits)
                        {
                            cells[$"A{row}"].PutValue(f);
                            cells[$"B{row}"].PutValue(y);
                            cells[$"C{row}"].PutValue(amount);
                            amount += 10;
                            row++;
                        }
                    }

                    // Define the source range for the pivot table.
                    string sourceRange = $"=Sheet1!A1:C{row - 1}";

                    // Add a pivot table using the non‑obsolete overload.
                    PivotTableCollection pivots = sheet.PivotTables;
                    var options = new PivotTableCreateOptions
                    {
                        // Preserve classic behavior (equivalent to the obsolete overload).
                        IsXlsClassic = true
                    };

                    // The Add method returns a PivotTable instance in recent API versions.
                    PivotTable pivot = pivots.Add(sourceRange, 11, 0, options);

                    // Add fields to the pivot table.
                    pivot.AddFieldToArea(PivotFieldType.Row, "Fruit");
                    pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                    pivot.AddFieldToArea(PivotFieldType.Data, "Amount");

                    // Hide the field headers.
                    pivot.ShowHeaders = false;

                    // Apply a style to make the pivot table look nicer.
                    pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium10;

                    // Refresh the pivot cache and calculate data.
                    pivot.PivotCache.Refresh();
                    pivot.CalculateData();

                    // Save the workbook to a file.
                    string outputPath = "PivotTableHideFieldHeaders.xlsx";
                    workbook.Save(outputPath, SaveFormat.Xlsx);

                    Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                    Console.WriteLine("The pivot table's field headers are hidden (ShowHeaders = false).");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}