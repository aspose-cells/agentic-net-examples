// Title: C# example: Convert nested JSON orders to Excel with Aspose.Cells smart markers and WorkbookDesigner
// Common Searches: c# aspocells smart markers example for nested JSON orders | how to map a list of orders with customer and items to Excel using Aspose.Cells | populate parent‑child tables in Excel from JSON using WorkbookDesigner in C# | aspocells smart marker TableStart TableEnd for nested collections tutorial | convert JSON array to .xlsx with Aspose.Cells smart markers C# | generate Excel report from JSON orders using Aspose.Cells WorkbookDesigner
// Tags: Aspose.Cells WorkbookDesigner JSON mapping | smart markers nested collection Excel C# | populate parent child tables Aspose.Cells | TableStart TableEnd smart marker syntax | JSON to XLSX conversion Aspose.Cells | C# generate Excel report from JSON

using System;
using System.Collections.Generic;
using System.Text.Json;
using Aspose.Cells;

namespace JsonToWorkbookSmartMarkers
{
    // Data model matching the JSON structure
    // The sample deserializes a JSON array of orders (including customer details and item lists) into a List<Order>, creates a workbook template, defines smart marker tables for the Orders collection and its nested Items collection using &TableStart and &TableEnd markers, binds the list as the "Orders" data source with WorkbookDesigner, processes the markers to fill the worksheet, and saves the populated report as OrdersReport.xlsx.
    public class Order
    {
        public string OrderId { get; set; }
        public Customer Customer { get; set; }
        public List<Item> Items { get; set; }
    }

    public class Customer
    {
        public string Name { get; set; }
        public string Email { get; set; }
    }

    public class Item
    {
        public string Product { get; set; }
        public int Quantity { get; set; }
        public double Price { get; set; }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Sample JSON document containing a list of orders with nested customer and items
            string json = @"
            [
                {
                    ""OrderId"": ""ORD001"",
                    ""Customer"": {
                        ""Name"": ""John Doe"",
                        ""Email"": ""john.doe@example.com""
                    },
                    ""Items"": [
                        { ""Product"": ""Apple"",  ""Quantity"": 3, ""Price"": 0.5 },
                        { ""Product"": ""Banana"", ""Quantity"": 5, ""Price"": 0.3 }
                    ]
                },
                {
                    ""OrderId"": ""ORD002"",
                    ""Customer"": {
                        ""Name"": ""Jane Smith"",
                        ""Email"": ""jane.smith@example.com""
                    },
                    ""Items"": [
                        { ""Product"": ""Orange"", ""Quantity"": 2, ""Price"": 0.6 },
                        { ""Product"": ""Grapes"", ""Quantity"": 1, ""Price"": 2.0 }
                    ]
                }
            ]";

            // Deserialize JSON into a strongly‑typed list
            List<Order> orders;
            try
            {
                orders = JsonSerializer.Deserialize<List<Order>>(json);
                if (orders == null)
                {
                    Console.WriteLine("Deserialization returned null. Exiting.");
                    return;
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("Failed to parse JSON: " + ex.Message);
                return;
            }

            // Create a new workbook that will serve as the template
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Orders";

            // Header row for Orders table
            sheet.Cells["A1"].PutValue("Order ID");
            sheet.Cells["B1"].PutValue("Customer Name");
            sheet.Cells["C1"].PutValue("Customer Email");

            // Smart markers for the Orders collection
            sheet.Cells["A2"].PutValue("&TableStart:Orders");          // Table start
            sheet.Cells["A3"].PutValue("&=OrderId");                  // Data row
            sheet.Cells["B3"].PutValue("&=Customer.Name");
            sheet.Cells["C3"].PutValue("&=Customer.Email");
            sheet.Cells["A4"].PutValue("&TableEnd:Orders");            // Table end

            // Header row for Order Items table (placed below the first table)
            sheet.Cells["A6"].PutValue("Order ID");
            sheet.Cells["B6"].PutValue("Product");
            sheet.Cells["C6"].PutValue("Quantity");
            sheet.Cells["D6"].PutValue("Price");

            // Smart markers for the nested Items collection
            sheet.Cells["A7"].PutValue("&TableStart:Orders.Items");
            sheet.Cells["A8"].PutValue("&=OrderId");    // Parent order reference
            sheet.Cells["B8"].PutValue("&=Product");
            sheet.Cells["C8"].PutValue("&=Quantity");
            sheet.Cells["D8"].PutValue("&=Price");
            sheet.Cells["A9"].PutValue("&TableEnd:Orders.Items");

            // Bind data source and process smart markers
            try
            {
                WorkbookDesigner designer = new WorkbookDesigner(workbook);
                designer.SetDataSource("Orders", orders);
                designer.Process();
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error during smart marker processing: " + ex.Message);
                return;
            }

            // Save the populated workbook
            string outputPath = "OrdersReport.xlsx";
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Failed to save workbook: " + ex.Message);
            }
        }
    }
}
