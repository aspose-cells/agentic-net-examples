// Title: How to apply conditional formatting to Aspose.Cells PivotTable values greater than a threshold in C#
// Common Searches: Aspose.Cells C# add conditional formatting to pivot table data cells based on value | C# pivot table conditional formatting using FormatCondition in Aspose.Cells | Highlight pivot table values over 100 with Aspose.Cells .NET | Apply style to PivotTable data area when sales exceed threshold using Aspose.Cells | Set orange‑red background for pivot table cells greater than a specific number in C#
// Tags: Aspose.Cells pivot table format condition | C# style pivot data body range | highlight cells greater than threshold in Excel using Aspose | conditional formatting for Excel Xlsx with Aspose.Cells | pivot table data area styling C#

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotConditionalFormatting
{
    // Shows how to create a workbook, build a pivot table from sample sales data, and use Aspose.Cells' FormatCondition to highlight cells in the pivot table's data area whose values exceed a defined threshold, applying an orange‑red bold style and saving the result as an Xlsx file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // 2. Populate sample data for the pivot table
                // Header row
                cells["A1"].Value = "Category";
                cells["B1"].Value = "Month";
                cells["C1"].Value = "Sales";

                // Data rows
                string[] categories = { "Fruit", "Fruit", "Vegetable", "Vegetable", "Fruit", "Vegetable" };
                string[] months = { "Jan", "Feb", "Jan", "Feb", "Mar", "Mar" };
                double[] sales = { 120, 80, 150, 60, 200, 90 };

                for (int i = 0; i < categories.Length; i++)
                {
                    int row = i + 2; // Data starts at row 2 (A2)
                    cells[$"A{row}"].Value = categories[i];
                    cells[$"B{row}"].Value = months[i];
                    cells[$"C{row}"].Value = sales[i];
                }

                // 3. Add a pivot table based on the data range (A1:C7) positioned at E3
                int pivotIndex = sheet.PivotTables.Add("=Sheet1!A1:C7", "E3", "SalesPivot");
                PivotTable pivot = sheet.PivotTables[pivotIndex];

                // 4. Configure the pivot table fields
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Column, "Month");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // 5. Refresh data using the recommended API and calculate the pivot table
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // 6. Add a conditional format to the pivot table
                int formatIdx = pivot.ConditionalFormats.Add();
                PivotConditionalFormat pFormat = pivot.ConditionalFormats[formatIdx];

                // Apply the format to the entire data area of the pivot table
                CellArea dataArea = pivot.DataBodyRange;
                pFormat.AddCellArea(dataArea);

                // 7. Create a format condition (CellValue > threshold)
                double threshold = 100.0;
                int conditionIdx = pFormat.FormatConditions.AddCondition(FormatConditionType.CellValue);
                FormatCondition condition = pFormat.FormatConditions[conditionIdx];
                condition.Operator = OperatorType.GreaterThan; // Correct operator enum
                condition.Formula1 = threshold.ToString(); // Formula1 expects a string

                // 8. Define the style that will be applied when the condition is met
                Style highlightStyle = workbook.CreateStyle();
                highlightStyle.ForegroundColor = Color.OrangeRed;
                highlightStyle.Pattern = BackgroundType.Solid;
                highlightStyle.Font.Color = Color.White;
                highlightStyle.Font.IsBold = true;

                // Assign the style to the condition
                condition.Style = highlightStyle;

                // 9. Save the workbook
                string outputPath = "PivotConditionalFormattingDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the pivot table with conditional formatting:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
