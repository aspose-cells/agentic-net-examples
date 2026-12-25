using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotConditionalFormattingDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            const string outputPath = "PivotConditionalFormatting.xlsx";

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // 2. Populate sample data
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Region");
                cells["C1"].PutValue("Sales");
                cells["D1"].PutValue("Cost");

                string[,] data = new string[,]
                {
                    { "Laptop", "North", "1200", "800" },
                    { "Laptop", "South", "1100", "750" },
                    { "Phone",  "North", "800",  "500" },
                    { "Phone",  "South", "850",  "520" },
                    { "Tablet", "North", "600",  "400" },
                    { "Tablet", "South", "620",  "410" }
                };

                for (int i = 0; i < data.GetLength(0); i++)
                {
                    int row = i + 2; // data starts at row 2 (A2)
                    cells[$"A{row}"].PutValue(data[i, 0]);
                    cells[$"B{row}"].PutValue(data[i, 1]);
                    cells[$"C{row}"].PutValue(double.Parse(data[i, 2]));
                    cells[$"D{row}"].PutValue(double.Parse(data[i, 3]));
                }

                // 3. Create a PivotTable based on the data range (A1:D7)
                PivotTableCollection pivots = sheet.PivotTables;
                int pivotIndex = pivots.Add("=Sheet1!A1:D7", "F3", "SalesPivot");
                PivotTable pivot = pivots[pivotIndex];

                // 4. Add fields to the PivotTable
                pivot.AddFieldToArea(PivotFieldType.Row, "Product");
                pivot.AddFieldToArea(PivotFieldType.Column, "Region");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // 5. Add a calculated field: Profit = Sales - Cost
                string calcFieldName = "Profit";
                string calcFormula = "Sales - Cost";
                pivot.AddCalculatedField(calcFieldName, calcFormula);

                // 6. Show the calculated field in the data area
                pivot.AddFieldToArea(PivotFieldType.Data, calcFieldName);

                // 7. Refresh the pivot cache and calculate data
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // 8. Apply conditional formatting to the Profit column of the pivot table
                // Create a style for the condition (light green background)
                Style conditionStyle = workbook.CreateStyle();
                conditionStyle.ForegroundColor = Color.LightGreen;
                conditionStyle.Pattern = BackgroundType.Solid;

                // Use PivotTable conditional formats (applies to the Profit data field)
                int formatIdx = pivot.ConditionalFormats.Add();
                PivotConditionalFormat pcf = pivot.ConditionalFormats[formatIdx];

                // Apply the format to the Profit data field (last added data field)
                pcf.AddFieldArea(PivotFieldType.Data, pivot.DataFields[pivot.DataFields.Count - 1]);

                // Add the condition: Profit > 100
                int conditionIdx = pcf.FormatConditions.AddCondition(FormatConditionType.CellValue);
                FormatCondition condition = pcf.FormatConditions[conditionIdx];
                condition.Operator = OperatorType.GreaterThan;
                condition.Formula1 = "100";
                condition.Style = conditionStyle;

                // 9. Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}