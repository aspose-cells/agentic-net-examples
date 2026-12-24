using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace OverwriteTableCellDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            const string outputPath = "OverwriteTableCellDemo.xlsx";

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Populate some sample data (including header row)
                cells["A1"].PutValue("ID");
                cells["B1"].PutValue("Name");
                cells["C1"].PutValue("Quantity");

                cells["A2"].PutValue(1);
                cells["B2"].PutValue("Apple");
                cells["C2"].PutValue(10);

                cells["A3"].PutValue(2);
                cells["B3"].PutValue("Banana");
                cells["C3"].PutValue(20);

                // Create a table (ListObject) that covers the data range A1:C3
                int tableIndex = worksheet.ListObjects.Add(0, 0, 2, 2, true);
                ListObject table = worksheet.ListObjects[tableIndex];
                table.DisplayName = "FruitTable";

                // Use DataRange.RefersTo to get the address of the table
                Console.WriteLine($"Created table '{table.DisplayName}' covering range {table.DataRange.RefersTo}.");

                // Choose a cell that belongs to the table – for example B2 (Name column, first data row)
                Cell targetCell = cells["B2"];
                Console.WriteLine($"Original value at {targetCell.Name}: {targetCell.StringValue}");

                // Retrieve the table that contains this cell using Cell.GetTable()
                ListObject containingTable = targetCell.GetTable();

                if (containingTable == null)
                {
                    Console.WriteLine("The selected cell does not belong to any table.");
                    return;
                }

                Console.WriteLine($"Cell {targetCell.Name} belongs to table '{containingTable.DisplayName}'.");

                // Overwrite the existing value using Cell.PutValue
                // isConverted = true (store as string), setStyle = false (keep existing style)
                targetCell.PutValue("Orange", true, false);
                Console.WriteLine($"New value at {targetCell.Name}: {targetCell.StringValue}");

                // Save the workbook to verify the change
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}