// Title: Create a dynamic named range that expands with a ListObject table and use it as a chart source in Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# create named range that automatically expands when rows are added | Use a ListObject table as chart data source with structured reference in Aspose.Cells | Programmatically resize an Excel table and keep the named range up to date using Aspose.Cells | Generate a column chart from a dynamic table range in Aspose.Cells .NET | Add rows to an Aspose.Cells ListObject and maintain a dynamic named range
// Tags: dynamic named range with ListObject Aspose.Cells | auto‑expand Excel table named range C# | chart series from structured reference Aspose.Cells | programmatic table resize Aspose.Cells | structured reference named range C#

using System;
using Aspose.Cells;
using Aspose.Cells.Tables;
using Aspose.Cells.Charts;

namespace DynamicNamedRangeDemo
{
    // The example demonstrates how to create a new workbook, add a ListObject (Excel table) on the first worksheet, define a named range that references the entire table via a structured reference (=MyTable[#All]), append additional rows, resize the table to include the new rows, verify that the named range reflects the expanded range, use the table columns as the source for a column chart, and save the workbook as an .xlsx file using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DataSheet";
                Cells cells = sheet.Cells;

                // 2. Populate initial data (header + 3 rows)
                cells["A1"].PutValue("ID");
                cells["B1"].PutValue("Value");

                for (int i = 2; i <= 4; i++)
                {
                    cells[$"A{i}"].PutValue($"Item{i - 1}");
                    cells[$"B{i}"].PutValue(i * 10);
                }

                // 3. Convert the range into a ListObject (Excel Table)
                ListObjectCollection tables = sheet.ListObjects;
                int tableIndex = tables.Add(0, 0, 3, 1, true); // rows are zero‑based
                ListObject table = tables[tableIndex];
                table.DisplayName = "MyTable";
                table.ShowHeaderRow = true;
                table.ShowTotals = true;
                table.ListColumns[1].TotalsCalculation = TotalsCalculation.Sum;

                // 4. Create a named range that points to the whole table using a structured reference.
                const string dynamicRangeName = "DynamicData";
                int nameIdx = workbook.Worksheets.Names.Add(dynamicRangeName);
                Name dynamicName = workbook.Worksheets.Names[nameIdx];
                dynamicName.RefersTo = $"=MyTable[#All]";

                Console.WriteLine($"Created named range '{dynamicRangeName}' with RefersTo = {dynamicName.RefersTo}");

                // 5. Add more rows to the table to demonstrate automatic expansion
                cells["A5"].PutValue("Item4");
                cells["B5"].PutValue(50);
                cells["A6"].PutValue("Item5");
                cells["B6"].PutValue(60);

                // Resize the table to include the new rows.
                int newTotalRows = (table.EndRow - table.StartRow + 1) + 2; // add two rows
                table.Resize(table.StartRow, table.StartColumn, newTotalRows, table.EndColumn - table.StartColumn + 1, true);

                Console.WriteLine("Added two more rows and resized the table.");

                // 6. Verify that the named range now reflects the expanded table
                Aspose.Cells.Range namedRange = workbook.Worksheets.GetRangeByName(dynamicRangeName);
                Console.WriteLine($"Named range '{dynamicRangeName}' now refers to address: {namedRange.RefersTo}");

                // 7. Use the dynamic named range as the source for a chart series
                int chartIndex = sheet.Charts.Add(ChartType.Column, 8, 0, 25, 7);
                Chart chart = sheet.Charts[chartIndex];
                chart.NSeries.Add("=MyTable[Value]", true);
                chart.NSeries.CategoryData = "=MyTable[ID]";
                chart.Title.Text = "Dynamic Table Chart";

                Console.WriteLine("Chart created using the dynamic named range as source.");

                // 8. Save the workbook
                string outputPath = "DynamicNamedRangeDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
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
