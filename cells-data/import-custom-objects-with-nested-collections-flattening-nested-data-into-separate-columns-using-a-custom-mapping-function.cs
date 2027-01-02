using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace FlattenNestedObjectsDemo
{
    // Sample domain classes
    public class Order
    {
        public int OrderId { get; set; }
        public Customer Customer { get; set; }
        public List<LineItem> LineItems { get; set; }
    }

    public class Customer
    {
        public string Name { get; set; }
        public string Email { get; set; }
    }

    public class LineItem
    {
        public string Product { get; set; }
        public int Quantity { get; set; }
        public decimal UnitPrice { get; set; }
    }

    class Program
    {
        // Mapping function that flattens an Order into a list of rows (each row is a dictionary of column name -> value)
        static List<Dictionary<string, object>> FlattenOrder(Order order)
        {
            var rows = new List<Dictionary<string, object>>();

            if (order.LineItems == null || order.LineItems.Count == 0)
            {
                // Even if there are no line items we still output a single row with order-level data
                var emptyRow = new Dictionary<string, object>
                {
                    { "OrderId", order.OrderId },
                    { "CustomerName", order.Customer?.Name },
                    { "CustomerEmail", order.Customer?.Email },
                    { "Product", null },
                    { "Quantity", null },
                    { "UnitPrice", null }
                };
                rows.Add(emptyRow);
                return rows;
            }

            foreach (var item in order.LineItems)
            {
                var row = new Dictionary<string, object>
                {
                    { "OrderId", order.OrderId },
                    { "CustomerName", order.Customer?.Name },
                    { "CustomerEmail", order.Customer?.Email },
                    { "Product", item.Product },
                    { "Quantity", item.Quantity },
                    { "UnitPrice", item.UnitPrice }
                };
                rows.Add(row);
            }

            return rows;
        }

        static void Main(string[] args)
        {
            try
            {
                // -------------------------------------------------
                // 1. Prepare sample data (in a real scenario this could be read from a file, DB, etc.)
                // -------------------------------------------------
                var orders = new List<Order>
                {
                    new Order
                    {
                        OrderId = 1001,
                        Customer = new Customer { Name = "Alice Johnson", Email = "alice@example.com" },
                        LineItems = new List<LineItem>
                        {
                            new LineItem { Product = "Laptop", Quantity = 1, UnitPrice = 1299.99m },
                            new LineItem { Product = "Mouse", Quantity = 2, UnitPrice = 25.50m }
                        }
                    },
                    new Order
                    {
                        OrderId = 1002,
                        Customer = new Customer { Name = "Bob Smith", Email = "bob.smith@example.com" },
                        LineItems = new List<LineItem>
                        {
                            new LineItem { Product = "Desk Chair", Quantity = 1, UnitPrice = 199.00m }
                        }
                    },
                    new Order
                    {
                        OrderId = 1003,
                        Customer = new Customer { Name = "Carol Lee", Email = "carol.lee@example.com" },
                        LineItems = new List<LineItem>() // Empty line items list
                    }
                };

                // -------------------------------------------------
                // 2. Create a new workbook and get the first worksheet
                // -------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // -------------------------------------------------
                // 3. Define column headers
                // -------------------------------------------------
                string[] headers = { "OrderId", "CustomerName", "CustomerEmail", "Product", "Quantity", "UnitPrice" };
                for (int col = 0; col < headers.Length; col++)
                {
                    cells[0, col].PutValue(headers[col]);
                }

                // -------------------------------------------------
                // 4. Flatten each order and write rows to the sheet
                // -------------------------------------------------
                int currentRow = 1; // start after header
                foreach (var order in orders)
                {
                    List<Dictionary<string, object>> flattenedRows = FlattenOrder(order);
                    foreach (var rowDict in flattenedRows)
                    {
                        for (int col = 0; col < headers.Length; col++)
                        {
                            object value = rowDict[headers[col]];
                            // Aspose.Cells handles nulls gracefully; PutValue will leave the cell empty
                            cells[currentRow, col].PutValue(value);
                        }
                        currentRow++;
                    }
                }

                // -------------------------------------------------
                // 5. Auto-fit columns for better readability
                // -------------------------------------------------
                worksheet.AutoFitColumns();

                // -------------------------------------------------
                // 6. Save the workbook
                // -------------------------------------------------
                string outputPath = Path.Combine(Directory.GetCurrentDirectory(), "FlattenedOrders.xlsx");
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to: {outputPath}");
            }
            catch (Exception ex)
            {
                // Do not hide failures – output full exception details
                Console.Error.WriteLine("An error occurred while generating the Excel file:");
                Console.Error.WriteLine(ex.ToString());
                Environment.Exit(1);
            }
        }
    }
}