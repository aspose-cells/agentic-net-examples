// Title: Create a pivot table from smart markers and refresh it after merging a DataTable with Aspose.Cells for .NET (C#)
// Common Searches: how to use smart markers to build a pivot table in Aspose.Cells C# | refreshing a pivot table after WorkbookDesigner merge in Aspose.Cells | Aspose.Cells C# example for merging DataTable into smart markers and updating pivot | generate pivot table from smart markers range and recalculate data in .NET | Aspose.Cells pivot table refresh after data source merge C# code sample
// Tags: smart markers to pivot table Aspose.Cells | pivot table refresh after data merge C# | WorkbookDesigner merge DataTable Aspose.Cells | Aspose.Cells generate pivot from smart markers | calculate pivot data Aspose.Cells .NET | export workbook to xlsx Aspose.Cells C#

using System;
using System.Data;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace SmartMarkerPivotDemo
{
    // This C# example demonstrates how to place smart markers in a worksheet, merge a DataTable using WorkbookDesigner, create a pivot table that references the smart‑marker range, refresh and calculate the pivot to reflect the merged data, and finally save the workbook as an XLSX file.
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

                // 2. Insert smart markers for the data source
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Sales");
                cells["A2"].PutValue("&Data!Product");
                cells["B2"].PutValue("&Data!Sales");

                // 3. Add a pivot table that points to a range large enough for the merged data
                string sourceRange = "A1:B20";
                string destinationCell = "D3";
                int pivotIndex = sheet.PivotTables.Add(sourceRange, destinationCell, "SmartMarkerPivot");
                PivotTable pivot = sheet.PivotTables[pivotIndex];

                // 4. Configure pivot fields
                pivot.AddFieldToArea(PivotFieldType.Row, "Product");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");
                pivot.DataFields[0].DisplayName = "Total Sales";

                // 5. Prepare the data source
                DataTable dt = new DataTable("Data");
                dt.Columns.Add("Product", typeof(string));
                dt.Columns.Add("Sales", typeof(double));
                dt.Rows.Add("Apple", 1200);
                dt.Rows.Add("Banana", 850);
                dt.Rows.Add("Cherry", 430);
                dt.Rows.Add("Date", 670);
                dt.Rows.Add("Elderberry", 290);

                // 6. Perform the smart marker merge
                WorkbookDesigner designer = new WorkbookDesigner(workbook);
                designer.SetDataSource(dt);
                designer.Process();

                // 7. Refresh the pivot to reflect the merged data
                pivot.RefreshData();
                pivot.CalculateData();

                // 8. Save the resulting workbook
                string outputPath = "SmartMarkerPivotResult.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
