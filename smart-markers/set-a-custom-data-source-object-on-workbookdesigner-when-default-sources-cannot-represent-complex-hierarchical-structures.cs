// Title: Create a custom ICellsDataTable to feed hierarchical Order‑Item data into WorkbookDesigner smart markers (C#)
// Common Searches: how to use WorkbookDesigner.SetDataSource with a custom ICellsDataTable in Aspose.Cells C# | flatten nested order and item objects for Aspose.Cells smart markers | example of hierarchical data source for Aspose.Cells smart markers using .NET | bind complex POCO hierarchy to Excel template with Aspose.Cells WorkbookDesigner | custom data source implementation for Aspose.Cells smart markers in C#
// Tags: custom ICellsDataTable implementation Aspose.Cells | WorkbookDesigner SetDataSource hierarchical data | smart markers flatten hierarchical objects C# | Aspose.Cells order item data source example | Excel template custom data source .NET

using System;
using System.Collections.Generic;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace CustomDataSourceDemo
{
    // Simple POCO classes representing hierarchical data
    // This example defines POCO classes for Order, Customer, and Item, implements a custom ICellsDataTable that flattens the Order‑Items hierarchy, creates an in‑memory workbook with smart markers referencing the custom source, assigns the data source via WorkbookDesigner.SetDataSource, processes the markers, and saves the populated Excel file.
    public class Order
    {
        public int OrderID { get; set; }
        public Customer Customer { get; set; }
        public List<Item> Items { get; set; }

        public Order(int orderId, Customer customer, List<Item> items)
        {
            OrderID = orderId;
            Customer = customer;
            Items = items;
        }
    }

    public class Customer
    {
        public string Name { get; set; }
        public string Country { get; set; }

        public Customer(string name, string country)
        {
            Name = name;
            Country = country;
        }
    }

    public class Item
    {
        public string ItemName { get; set; }
        public int Quantity { get; set; }

        public Item(string itemName, int quantity)
        {
            ItemName = itemName;
            Quantity = quantity;
        }
    }

    // Custom data source implementing ICellsDataTable.
    // It flattens the hierarchical Order -> Items structure into a tabular form.
    public class OrderItemDataSource : ICellsDataTable
    {
        private readonly List<Order> _orders;
        private readonly List<FlatRow> _flatRows = new List<FlatRow>();
        private int _currentRow = -1;

        // Internal representation of a flattened row.
        private class FlatRow
        {
            public int OrderID { get; set; }
            public string CustomerName { get; set; }
            public string CustomerCountry { get; set; }
            public string ItemName { get; set; }
            public int Quantity { get; set; }
        }

        public OrderItemDataSource(List<Order> orders)
        {
            _orders = orders ?? throw new ArgumentNullException(nameof(orders));
            BuildFlatRows();
        }

        // Build a flat list of rows from the hierarchical data.
        private void BuildFlatRows()
        {
            foreach (var order in _orders)
            {
                if (order.Items == null) continue;
                foreach (var item in order.Items)
                {
                    _flatRows.Add(new FlatRow
                    {
                        OrderID = order.OrderID,
                        CustomerName = order.Customer?.Name ?? string.Empty,
                        CustomerCountry = order.Customer?.Country ?? string.Empty,
                        ItemName = item.ItemName,
                        Quantity = item.Quantity
                    });
                }
            }
        }

        // ICellsDataTable members
        public object this[int rowIndex, int columnIndex]
        {
            get
            {
                var row = _flatRows[rowIndex];
                switch (columnIndex)
                {
                    case 0: return row.OrderID;
                    case 1: return row.CustomerName;
                    case 2: return row.CustomerCountry;
                    case 3: return row.ItemName;
                    case 4: return row.Quantity;
                    default: throw new IndexOutOfRangeException("Invalid column index.");
                }
            }
        }

        public object this[int rowIndex] => _flatRows[rowIndex];

        public object this[string columnName]
        {
            get
            {
                if (_currentRow < 0 || _currentRow >= _flatRows.Count)
                    throw new InvalidOperationException("Current row is out of range.");

                var row = _flatRows[_currentRow];
                return columnName switch
                {
                    "OrderID" => row.OrderID,
                    "CustomerName" => row.CustomerName,
                    "CustomerCountry" => row.CustomerCountry,
                    "ItemName" => row.ItemName,
                    "Quantity" => row.Quantity,
                    _ => throw new ArgumentException($"Column '{columnName}' does not exist.")
                };
            }
        }

        public int RowCount => _flatRows.Count;

        public int ColumnCount => 5; // OrderID, CustomerName, CustomerCountry, ItemName, Quantity

        public int Count => _flatRows.Count;

        public string[] Columns => new[] { "OrderID", "CustomerName", "CustomerCountry", "ItemName", "Quantity" };

        public void BeforeFirst()
        {
            _currentRow = -1;
        }

        public bool Next()
        {
            _currentRow++;
            return _currentRow < _flatRows.Count;
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Prepare hierarchical data
                var orders = new List<Order>
                {
                    new Order(
                        orderId: 1001,
                        customer: new Customer("Alice", "USA"),
                        items: new List<Item>
                        {
                            new Item("Laptop", 2),
                            new Item("Mouse", 5)
                        }),
                    new Order(
                        orderId: 1002,
                        customer: new Customer("Bob", "UK"),
                        items: new List<Item>
                        {
                            new Item("Keyboard", 3),
                            new Item("Monitor", 1),
                            new Item("USB Cable", 10)
                        })
                };

                // 2. Create a workbook template with smart markers
                // The template is created in memory to avoid external files.
                var workbook = new Workbook();
                var ws = workbook.Worksheets[0];
                ws.Name = "Report";

                // Header row
                ws.Cells["A1"].PutValue("Order ID");
                ws.Cells["B1"].PutValue("Customer Name");
                ws.Cells["C1"].PutValue("Country");
                ws.Cells["D1"].PutValue("Item");
                ws.Cells["E1"].PutValue("Quantity");

                // Smart marker row (will be repeated for each flat row)
                ws.Cells["A2"].PutValue("&=OrderItem.OrderID");
                ws.Cells["B2"].PutValue("&=OrderItem.CustomerName");
                ws.Cells["C2"].PutValue("&=OrderItem.CustomerCountry");
                ws.Cells["D2"].PutValue("&=OrderItem.ItemName");
                ws.Cells["E2"].PutValue("&=OrderItem.Quantity");

                // 3. Initialize WorkbookDesigner with the template workbook
                var designer = new WorkbookDesigner(workbook);

                // 4. Set the custom data source that implements ICellsDataTable
                designer.SetDataSource("OrderItem", new OrderItemDataSource(orders));

                // 5. Process the smart markers
                designer.Process();

                // 6. Save the result
                const string outputPath = "CustomDataSourceResult.xlsx";
                designer.Workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Explicitly surface any failure – do not hide it.
                Console.Error.WriteLine("An error occurred while generating the workbook:");
                Console.Error.WriteLine(ex.ToString());
                Environment.Exit(1);
            }
        }
    }
}
