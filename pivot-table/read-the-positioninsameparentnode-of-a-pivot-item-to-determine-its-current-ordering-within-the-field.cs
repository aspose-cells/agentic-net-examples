// Title: C# example: Get PivotItem.PositionInSameParentNode to determine row field order in an Aspose.Cells pivot table
// Common Searches: how to get the PositionInSameParentNode of a PivotItem in Aspose.Cells C# | determine the order of items in a row field of an Aspose.Cells pivot table | read pivot item position within the same parent node using Aspose.Cells for .NET | C# code to list pivot items and their positions in an Excel pivot table with Aspose.Cells | retrieve specific pivot item by name and its position in Aspose.Cells
// Tags: Aspose.Cells PivotItem ordering | C# Aspose.Cells pivot table item position | enumerate row field items Aspose.Cells | retrieve specific pivot item by name Aspose.Cells | read PivotItem PositionInSameParentNode C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotItemPositionDemo
{
    // The sample loads or creates an Excel workbook, builds a pivot table with Vendor, Item, Year, and Sales fields, refreshes the cache, then iterates the 'Item' row field's PivotItems, printing each item's PositionInSameParentNode value. It also demonstrates looking up a specific item ("DIF400") by name to show its position before saving the workbook as PivotItemPositionDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            const string sourceFile = "PivotData.xlsx";

            Workbook workbook;
            Worksheet dataSheet;
            Worksheet pivotSheet;
            PivotTable pivotTable;

            // Load existing workbook or create a new one with sample data
            if (File.Exists(sourceFile))
            {
                try
                {
                    workbook = new Workbook(sourceFile);
                    dataSheet = workbook.Worksheets[0];
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook \"{sourceFile}\": {ex.Message}");
                    return;
                }
            }
            else
            {
                try
                {
                    workbook = new Workbook();
                    dataSheet = workbook.Worksheets[0];
                    dataSheet.Name = "Data";

                    // Header row
                    dataSheet.Cells["A1"].PutValue("Vendor");
                    dataSheet.Cells["B1"].PutValue("Item");
                    dataSheet.Cells["C1"].PutValue("Year");
                    dataSheet.Cells["D1"].PutValue("Sales");

                    // Sample rows
                    string[,] rows = new string[,]
                    {
                        { "Acme", "4H12", "2019", "1200" },
                        { "Acme", "DIF400", "2019", "850" },
                        { "Beta", "CA32", "2020", "430" },
                        { "Beta", "AAA3", "2020", "670" },
                        { "Acme", "4H12", "2020", "1500" },
                        { "Beta", "CA32", "2021", "500" }
                    };

                    for (int i = 0; i < rows.GetLength(0); i++)
                    {
                        for (int j = 0; j < rows.GetLength(1); j++)
                        {
                            dataSheet.Cells[i + 2, j].PutValue(rows[i, j]);
                        }
                    }

                    workbook.Save(sourceFile);
                    Console.WriteLine($"Sample workbook \"{sourceFile}\" created.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to create sample workbook: {ex.Message}");
                    return;
                }
            }

            // Add a worksheet that will host the pivot table
            pivotSheet = workbook.Worksheets.Add("PivotTable");

            // Create the pivot table if it does not already exist
            if (pivotSheet.PivotTables.Count == 0)
            {
                string sourceRange = $"='{dataSheet.Name}'!A1:D{dataSheet.Cells.MaxDataRow + 1}";
                int pivotIndex = pivotSheet.PivotTables.Add(sourceRange, "A3", "DemoPivot");
                pivotTable = pivotSheet.PivotTables[pivotIndex];

                // Add fields: Vendor (row), Item (row), Year (column), Sales (data)
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Vendor");
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Item");
                pivotTable.AddFieldToArea(PivotFieldType.Column, "Year");
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Sales");

                // Refresh cache and calculate data
                try
                {
                    pivotTable.PivotCache.Refresh();
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error refreshing pivot cache: {ex.Message}");
                }
                pivotTable.CalculateData();
            }
            else
            {
                pivotTable = pivotSheet.PivotTables[0];
                try
                {
                    pivotTable.PivotCache.Refresh();
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error refreshing pivot cache: {ex.Message}");
                }
                pivotTable.CalculateData();
            }

            // Locate the "Item" row field
            PivotField itemField = null;
            foreach (PivotField field in pivotTable.RowFields)
            {
                if (field.Name.Equals("Item", StringComparison.OrdinalIgnoreCase))
                {
                    itemField = field;
                    break;
                }
            }

            if (itemField == null)
            {
                Console.WriteLine("The pivot table does not contain a row field named \"Item\".");
                return;
            }

            // Iterate through all pivot items and display PositionInSameParentNode
            Console.WriteLine($"Pivot Items for field \"{itemField.Name}\" and their PositionInSameParentNode:");
            foreach (PivotItem pItem in itemField.PivotItems)
            {
                int position = pItem.PositionInSameParentNode;
                Console.WriteLine($"  Item Name = \"{pItem.Name}\", PositionInSameParentNode = {position}");
            }

            // Demonstrate reading the position of a specific item
            string specificItemName = "DIF400";
            PivotItem specificItem = null;
            try
            {
                specificItem = itemField.PivotItems[specificItemName];
            }
            catch
            {
                // Item not found – keep specificItem null
            }

            if (specificItem != null)
            {
                Console.WriteLine($"\nSpecific item \"{specificItemName}\" has PositionInSameParentNode = {specificItem.PositionInSameParentNode}");
            }
            else
            {
                Console.WriteLine($"\nItem \"{specificItemName}\" not found in the pivot field.");
            }

            // Save the workbook (optional)
            const string outputFile = "PivotItemPositionDemo.xlsx";
            try
            {
                workbook.Save(outputFile);
                Console.WriteLine($"\nWorkbook saved as \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"\nFailed to save workbook: {ex.Message}");
            }
        }
    }
}
