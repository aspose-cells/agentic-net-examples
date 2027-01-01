// Title: Use a variable array smart marker to populate rows from a List<Item> in Aspose.Cells for .NET (C#)
// Common Searches: how to expand a row with &=[Items] smart marker using a List of objects in Aspose.Cells C# | binding a List<Item> to smart markers for Excel export with Aspose.Cells .NET | populate Excel table from a one‑dimensional collection using array marker in Aspose.Cells | C# example of variable array marker with &Items.Name and &Items.Value in Aspose.Cells | Aspose.Cells WorkbookDesigner process array marker for List<T> data source
// Tags: array smart marker Aspose.Cells C# | WorkbookDesigner bind List<T> to smart markers | expand rows from collection Excel Aspose.Cells | populate worksheet from one-dimensional list | smart marker array marker Excel export

using System;
using System.Collections.Generic;
using Aspose.Cells;
using Aspose.Cells.Utility;

namespace AsposeCellsArrayMarkerDemo
{
    // Simple data class representing a one‑dimensional collection item
    // The example creates a workbook, defines a List<Item> with Name and Value fields, places smart markers &Items.Name, &Items.Value and an array marker &=[Items] in a template row, binds the list to WorkbookDesigner, processes the markers to repeat the row for each item, and saves the result as ArrayMarkerResult.xlsx.
    public class Item
    {
        public string Name { get; set; }
        public double Value { get; set; }

        public Item(string name, double value)
        {
            Name = name;
            Value = value;
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Prepare the one‑dimensional collection that will be used as a data source
                // -----------------------------------------------------------------
                List<Item> items = new List<Item>
                {
                    new Item("Apple", 1.25),
                    new Item("Banana", 0.80),
                    new Item("Orange", 1.10),
                    new Item("Grapes", 2.00)
                };

                // -----------------------------------------------------------------
                // 2. Create a new workbook and set up the template with smart markers
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Header row
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Price");

                // Row that contains field markers
                // The markers reference the fields of the Item class
                sheet.Cells["A2"].PutValue("&Items.Name");   // Name field
                sheet.Cells["B2"].PutValue("&Items.Value"); // Value field

                // Array marker – placed in any cell of the same row (C2 in this case)
                // This tells Aspose.Cells to repeat the row for each element in the collection
                sheet.Cells["C2"].PutValue("&=[Items]");

                // -----------------------------------------------------------------
                // 3. Use WorkbookDesigner to bind the collection to the smart markers
                // -----------------------------------------------------------------
                WorkbookDesigner designer = new WorkbookDesigner(workbook);
                // Bind the collection with a name that matches the marker prefix ("Items")
                designer.SetDataSource("Items", items);

                // Process the smart markers – the array marker will expand the row automatically
                designer.Process();

                // -----------------------------------------------------------------
                // 4. Save the result
                // -----------------------------------------------------------------
                string outputPath = "ArrayMarkerResult.xlsx";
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
