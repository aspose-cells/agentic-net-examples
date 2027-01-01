using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AddCalculatedItemDemo
{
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
                cells["A1"].Value = "Fruit";
                cells["A2"].Value = "grape";
                cells["A3"].Value = "kiwi";
                cells["A4"].Value = "grape";
                cells["A5"].Value = "kiwi";

                cells["B1"].Value = "Sales";
                cells["B2"].Value = 50;
                cells["B3"].Value = 70;
                cells["B4"].Value = 30;
                cells["B5"].Value = 20;

                // Add a pivot table that covers the data range A1:B5
                int pivotIndex = sheet.PivotTables.Add("A1:B5", "D1", "FruitPivot");
                PivotTable pivot = sheet.PivotTables[pivotIndex];

                // Add fields: Fruit as a row field and Sales as a data field
                pivot.AddFieldToArea(PivotFieldType.Row, "Fruit");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // Retrieve the row field (Fruit) to which we will add a calculated item
                PivotField fruitField = pivot.RowFields[0];

                // Add a calculated item that sums the sales of grape and kiwi
                // The formula uses the item names exactly as they appear in the source data
                fruitField.AddCalculatedItem("grape_kiwi_total", "=grape + kiwi");

                // Refresh the pivot cache and recalculate the pivot table to apply the new item
                pivot.RefreshData();
                pivot.CalculateData();

                // Save the workbook
                string outputPath = "PivotWithCalculatedItem.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("Error while creating pivot table with calculated item:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}