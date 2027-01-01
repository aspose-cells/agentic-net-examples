using System;
using System.Collections.Generic;
using System.Linq;
using Aspose.Cells;

namespace AsposeCellsNestedObjectsDemo
{
    // Domain model: Order with nested collection of LineItem
    public class Order
    {
        public int OrderId { get; set; }
        public string? CustomerName { get; set; }
        public List<LineItem> LineItems { get; set; } = new List<LineItem>();
    }

    public class LineItem
    {
        public string? Product { get; set; }
        public int Quantity { get; set; }
        public decimal UnitPrice { get; set; }
    }

    // Flattened representation that will be imported into the worksheet
    public class FlattenedOrderLine
    {
        public int OrderId { get; set; }
        public string? CustomerName { get; set; }
        public string? Product { get; set; }
        public int Quantity { get; set; }
        public decimal UnitPrice { get; set; }
        public decimal Total => Quantity * UnitPrice;
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Prepare sample data
                List<Order> orders = GetSampleOrders();

                // 2. Flatten nested collections
                List<FlattenedOrderLine> flatRows = FlattenOrders(orders).ToList();

                // 3. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // 4. Define import options – show column headers based on property names
                ImportTableOptions importOptions = new ImportTableOptions
                {
                    IsFieldNameShown = true // Show property names as header row
                };

                // 5. Import the flattened data into the worksheet starting at cell A1
                int importedRows = cells.ImportCustomObjects(flatRows.ToArray(), 0, 0, importOptions);
                Console.WriteLine($"Successfully imported {importedRows} rows (including header).");

                // Auto‑fit columns after import
                worksheet.AutoFitColumns();

                // 6. Optionally format the Total column as currency
                Style currencyStyle = workbook.CreateStyle();
                currencyStyle.Custom = "\"$\"#,##0.00";
                int totalColumnIndex = cells[0, 5].Column; // Column F (0‑based)
                for (int row = 1; row < importedRows; row++) // Skip header row
                {
                    cells[row, totalColumnIndex].SetStyle(currencyStyle);
                }

                // 7. Save the workbook to disk
                string outputPath = "FlattenedOrders.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Report any failures
                Console.Error.WriteLine($"Error: {ex.GetType().Name} - {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        // Sample data generator
        private static List<Order> GetSampleOrders()
        {
            return new List<Order>
            {
                new Order
                {
                    OrderId = 1001,
                    CustomerName = "Alice Johnson",
                    LineItems = new List<LineItem>
                    {
                        new LineItem { Product = "Laptop", Quantity = 1, UnitPrice = 1299.99m },
                        new LineItem { Product = "Mouse", Quantity = 2, UnitPrice = 25.50m }
                    }
                },
                new Order
                {
                    OrderId = 1002,
                    CustomerName = "Bob Smith",
                    LineItems = new List<LineItem>
                    {
                        new LineItem { Product = "Desk Chair", Quantity = 1, UnitPrice = 199.00m },
                        new LineItem { Product = "Monitor", Quantity = 2, UnitPrice = 299.99m },
                        new LineItem { Product = "Keyboard", Quantity = 1, UnitPrice = 49.99m }
                    }
                },
                new Order
                {
                    OrderId = 1003,
                    CustomerName = "Carol Lee",
                    LineItems = new List<LineItem>
                    {
                        new LineItem { Product = "Smartphone", Quantity = 3, UnitPrice = 699.00m }
                    }
                }
            };
        }

        // Custom mapping function that flattens Order → multiple FlattenedOrderLine rows
        private static IEnumerable<FlattenedOrderLine> FlattenOrders(IEnumerable<Order> orders)
        {
            foreach (var order in orders)
            {
                if (order.LineItems == null || order.LineItems.Count == 0)
                {
                    // Preserve orders with no line items – output a row with empty product fields
                    yield return new FlattenedOrderLine
                    {
                        OrderId = order.OrderId,
                        CustomerName = order.CustomerName,
                        Product = string.Empty,
                        Quantity = 0,
                        UnitPrice = 0m
                    };
                }
                else
                {
                    foreach (var item in order.LineItems)
                    {
                        yield return new FlattenedOrderLine
                        {
                            OrderId = order.OrderId,
                            CustomerName = order.CustomerName,
                            Product = item.Product,
                            Quantity = item.Quantity,
                            UnitPrice = item.UnitPrice
                        };
                    }
                }
            }
        }
    }
}