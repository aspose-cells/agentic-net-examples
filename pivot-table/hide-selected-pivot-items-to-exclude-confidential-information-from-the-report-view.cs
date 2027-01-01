using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace HidePivotItemsDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook and populate it with sample data
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Header row
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Region");
                cells["C1"].PutValue("Sales");

                // Sample data rows
                string[,] data = new string[,]
                {
                    { "Apple",  "North", "1200" },
                    { "Apple",  "South", "800"  },
                    { "Orange", "North", "1500" },
                    { "Orange", "South", "1100" },
                    { "Banana", "North", "900"  },
                    { "Banana", "South", "700"  }
                };

                for (int i = 0; i < data.GetLength(0); i++)
                {
                    cells[i + 2, 0].PutValue(data[i, 0]); // Product
                    cells[i + 2, 1].PutValue(data[i, 1]); // Region
                    cells[i + 2, 2].PutValue(Convert.ToDouble(data[i, 2])); // Sales
                }

                // -----------------------------------------------------------------
                // 2. Add a PivotTable based on the data range
                // -----------------------------------------------------------------
                // Data range: A1:C7 (including header)
                string sourceData = "=Sheet1!A1:C7";

                // Destination cell E3 -> row index 2, column index 4 (zero‑based)
                PivotTableCreateOptions options = new PivotTableCreateOptions
                {
                    // Preserve classic behavior (equivalent to the obsolete overload)
                    IsXlsClassic = true
                };

                // Add the pivot table and obtain the PivotTable object directly
                PivotTable pivot = sheet.PivotTables.Add(sourceData, 2, 4, options);

                // Add fields to the PivotTable
                // Row field: Product
                // Column field: Region
                // Data field: Sales (Sum – default)
                pivot.AddFieldToArea(PivotFieldType.Row, "Product");
                pivot.AddFieldToArea(PivotFieldType.Column, "Region");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // Set number format for the data field
                PivotField dataField = pivot.DataFields[0];
                dataField.NumberFormat = "#,##0";

                // Refresh cache and calculate the PivotTable
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // -----------------------------------------------------------------
                // 3. Hide selected pivot items (e.g., confidential product "Apple")
                // -----------------------------------------------------------------
                PivotField productField = pivot.RowFields[0];

                foreach (PivotItem item in productField.PivotItems)
                {
                    if (string.Equals(item.Name, "Apple", StringComparison.OrdinalIgnoreCase))
                    {
                        item.IsHidden = true;
                    }
                }

                // Refresh after changing visibility
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // -----------------------------------------------------------------
                // 4. Save the workbook
                // -----------------------------------------------------------------
                string outputPath = "HiddenPivotItemsDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}