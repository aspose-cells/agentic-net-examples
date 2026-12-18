// Title: Import a specific list element by index using Aspose.Cells smart markers in C#
// Common Searches: Aspose.Cells smart marker retrieve third item from a list in C# | C# use &=Orders[2].ItemName to access a collection element with WorkbookDesigner | set data source for a collection and access element by index in Aspose.Cells | smart marker syntax for accessing a list element by its index Aspose.Cells | process smart markers to output a specific collection item in C#
// Tags: smart marker index access Aspose.Cells | WorkbookDesigner collection data source C# | Aspose.Cells retrieve list element by index | smart marker array element syntax | Aspose.Cells save workbook xlsx

using System;
using System.Collections.Generic;
using Aspose.Cells;

namespace AsposeCellsSmartMarkerDemo
{
    // The example creates a workbook, places the smart marker "&=Orders[2].ItemName" in cell A1, binds a List<Order> as the data source for the "Orders" collection, processes the marker with WorkbookDesigner to output the ItemName of the third order, and saves the result as an XLSX file.
    public class Order
    {
        public string ItemName { get; set; } = string.Empty;
    }

    class Program
    {
        static void Main()
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Place a smart marker that references the third element (index 2) of the Orders collection
            sheet.Cells["A1"].PutValue("&=Orders[2].ItemName");

            // Prepare data source
            List<Order> orders = new List<Order>
            {
                new Order { ItemName = "Apple" },
                new Order { ItemName = "Banana" },
                new Order { ItemName = "Cherry" },
                new Order { ItemName = "Date" }
            };

            // Process smart markers using WorkbookDesigner
            try
            {
                WorkbookDesigner designer = new WorkbookDesigner(workbook);
                designer.SetDataSource("Orders", orders);
                designer.Process();
                Console.WriteLine("Smart marker processed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error processing smart markers: " + ex.Message);
                return;
            }

            // Verify the result
            string result = sheet.Cells["A1"].StringValue;
            Console.WriteLine($"Cell A1 value after processing: {result}");

            // Save the workbook
            string outputPath = "SmartMarkerResult.xlsx";
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error saving workbook: " + ex.Message);
            }
        }
    }
}
