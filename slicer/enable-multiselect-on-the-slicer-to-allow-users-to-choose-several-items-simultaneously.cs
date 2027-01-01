using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Slicers;
using Aspose.Cells.Tables;

namespace EnableSlicerMultiSelect
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // -----------------------------------------------------------------
                // 2. Populate sample data (a simple sales table)
                // -----------------------------------------------------------------
                // Header
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Region");
                cells["C1"].PutValue("Sales");

                // Data rows
                string[,] data = new string[,]
                {
                    { "Apple",  "North", "120" },
                    { "Apple",  "South", "150" },
                    { "Banana", "North", "80"  },
                    { "Banana", "South", "90"  },
                    { "Cherry", "North", "200" },
                    { "Cherry", "South", "210" }
                };

                for (int r = 0; r < data.GetLength(0); r++)
                {
                    cells[r + 1, 0].PutValue(data[r, 0]); // Product
                    cells[r + 1, 1].PutValue(data[r, 1]); // Region
                    cells[r + 1, 2].PutValue(int.Parse(data[r, 2])); // Sales
                }

                // -----------------------------------------------------------------
                // 3. Convert the range into a table (required for slicer source)
                // -----------------------------------------------------------------
                int tableIndex = sheet.ListObjects.Add(0, 0, data.GetLength(0), 2, true);
                ListObject table = sheet.ListObjects[tableIndex];
                table.TableStyleType = TableStyleType.TableStyleMedium2;

                // -----------------------------------------------------------------
                // 4. Add a pivot table based on the table (use non‑obsolete overload)
                // -----------------------------------------------------------------
                PivotTableCollection pivots = sheet.PivotTables;
                // The Add overload that returns a PivotTable object is used here.
                PivotTable pivot = pivots.Add("A1:C7", 2, 4);
                pivot.AddFieldToArea(PivotFieldType.Row, "Product");
                pivot.AddFieldToArea(PivotFieldType.Column, "Region");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                // Refresh data
                pivot.PivotCache.Refresh();

                // -----------------------------------------------------------------
                // 5. Add a slicer linked to the "Product" field of the pivot table
                // -----------------------------------------------------------------
                int slicerIndex = sheet.Slicers.Add(pivot, "Product", "G2");
                Slicer slicer = sheet.Slicers[slicerIndex];

                // -----------------------------------------------------------------
                // 6. Multi‑select is enabled by default; optionally pre‑select items
                // -----------------------------------------------------------------
                SlicerCacheItemCollection items = slicer.SlicerCache.SlicerCacheItems;
                for (int i = 0; i < items.Count; i++)
                {
                    // Select "Apple" and "Cherry" only
                    if (items[i].Value == "Apple" || items[i].Value == "Cherry")
                    {
                        items[i].Selected = true;
                    }
                    else
                    {
                        items[i].Selected = false;
                    }
                }

                // -----------------------------------------------------------------
                // 7. Save the workbook
                // -----------------------------------------------------------------
                string outFile = "SlicerMultiSelectDemo.xlsx";
                workbook.Save(outFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outFile}'.");
                Console.WriteLine("The slicer on the worksheet now supports multi‑select.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}