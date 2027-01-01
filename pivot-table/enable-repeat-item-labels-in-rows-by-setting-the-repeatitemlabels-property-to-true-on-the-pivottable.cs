// Title: How to enable repeating item labels for rows and columns in an Aspose.Cells PivotTable using C#
// Common Searches: Aspose.Cells C# set IsRepeatItemLabels true for pivot row fields | repeat item labels in Excel pivot table with Aspose.Cells .NET | C# example to enable label repetition in Aspose.Cells pivot tables | how to make row field labels repeat in an Aspose.Cells PivotTable | Aspose.Cells PivotTable repeat item labels for column fields C#
// Tags: Aspose.Cells PivotTable IsRepeatItemLabels | C# enable repeating row labels in pivot | Aspose.Cells repeat column labels | Excel pivot label repetition with Aspose | C# Aspose.Cells pivot label repeat example

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace EnableRepeatItemLabels
{
    // The sample creates a workbook, fills it with sample sales data, adds a PivotTable, places Category and SubCategory as row fields and Amount as a data field, then sets IsRepeatItemLabels to true for each row and column field so that labels repeat, refreshes and calculates the pivot, and saves the result as RepeatItemLabelsDemo.xlsx.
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
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("SubCategory");
                cells["C1"].PutValue("Amount");

                string[,] sampleData = new string[,]
                {
                    { "Fruit", "Apple", "120" },
                    { "Fruit", "Banana", "80" },
                    { "Fruit", "Apple", "150" },
                    { "Vegetable", "Carrot", "200" },
                    { "Vegetable", "Broccoli", "130" },
                    { "Vegetable", "Carrot", "170" }
                };

                for (int i = 0; i < sampleData.GetLength(0); i++)
                {
                    int row = i + 2; // Data starts at row 2
                    cells[$"A{row}"].PutValue(sampleData[i, 0]);
                    cells[$"B{row}"].PutValue(sampleData[i, 1]);
                    cells[$"C{row}"].PutValue(Convert.ToDouble(sampleData[i, 2]));
                }

                // Add a pivot table based on the data range A1:C7
                int pivotIndex = sheet.PivotTables.Add("A1:C7", "E3", "SalesPivot");
                PivotTable pivot = sheet.PivotTables[pivotIndex];

                // Configure the pivot fields
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Row, "SubCategory");
                pivot.AddFieldToArea(PivotFieldType.Data, "Amount");

                // Enable repeating item labels for each row field
                foreach (PivotField rowField in pivot.RowFields)
                {
                    rowField.IsRepeatItemLabels = true;
                }

                // (Optional) Enable repeating item labels for column fields as well
                foreach (PivotField colField in pivot.ColumnFields)
                {
                    colField.IsRepeatItemLabels = true;
                }

                // Refresh and calculate the pivot table to populate data
                pivot.RefreshData();
                pivot.CalculateData();

                // Save the workbook
                string outputPath = "RepeatItemLabelsDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'. Repeat item labels are enabled.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
