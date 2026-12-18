// Title: Create an Excel workbook from nested Order, Customer, and LineItem objects using Aspose.Cells smart marker ranges in C#
// Common Searches: how to generate Excel from nested collections with Aspose.Cells WorkbookDesigner C# | using smart marker range syntax to export hierarchical data to .xlsx in C# | Aspose.Cells map child list inside parent object with smart markers example | C# code sample for smart markers with orders and line items in Excel | populate Excel template with nested objects using Aspose.Cells smart markers
// Tags: WorkbookDesigner smart marker range | nested object mapping Aspose.Cells | C# generate Excel from orders hierarchy | smart markers child collection export | Excel template population with hierarchical data

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace SmartMarkerNestedObjectsDemo
{
    // Data model definitions
    // The sample builds a list of Order objects that contain Customer and LineItem collections, creates an in‑memory Excel template with smart‑marker rows for orders and their line items, binds the Orders collection to a WorkbookDesigner, processes the smart markers to expand the defined ranges, and saves the populated workbook as GeneratedOrders.xlsx while ensuring the output directory exists.
    public class Order
    {
        public int OrderId { get; set; }
        public DateTime OrderDate { get; set; }
        public Customer Customer { get; set; } = null!;
        public List<LineItem> LineItems { get; set; } = null!;
    }

    public class Customer
    {
        public string Name { get; set; } = null!;
        public string Email { get; set; } = null!;
    }

    public class LineItem
    {
        public string ProductName { get; set; } = null!;
        public int Quantity { get; set; }
        public double UnitPrice { get; set; }

        public double Total => Quantity * UnitPrice;
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Prepare sample data (nested object hierarchy)
                List<Order> orders = GetSampleOrders();

                // 2. Create a template workbook in memory and place smart markers
                Workbook templateWorkbook = CreateTemplateWorkbook();

                // 3. Process smart markers with the nested data
                WorkbookDesigner designer = new WorkbookDesigner(templateWorkbook);
                designer.SetDataSource("Orders", orders);
                designer.Process();

                // 4. Save the generated workbook
                string outputPath = "GeneratedOrders.xlsx";
                EnsureDirectoryExists(outputPath);
                designer.Workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook generated successfully at: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        // Generates a list of orders with nested customers and line items
        private static List<Order> GetSampleOrders()
        {
            return new List<Order>
            {
                new Order
                {
                    OrderId = 1001,
                    OrderDate = new DateTime(2023, 7, 15),
                    Customer = new Customer { Name = "Alice Johnson", Email = "alice@example.com" },
                    LineItems = new List<LineItem>
                    {
                        new LineItem { ProductName = "Laptop", Quantity = 1, UnitPrice = 1200.00 },
                        new LineItem { ProductName = "Mouse", Quantity = 2, UnitPrice = 25.50 }
                    }
                },
                new Order
                {
                    OrderId = 1002,
                    OrderDate = new DateTime(2023, 7, 18),
                    Customer = new Customer { Name = "Bob Smith", Email = "bob@example.com" },
                    LineItems = new List<LineItem>
                    {
                        new LineItem { ProductName = "Desk Chair", Quantity = 1, UnitPrice = 150.00 },
                        new LineItem { ProductName = "Monitor", Quantity = 2, UnitPrice = 300.00 },
                        new LineItem { ProductName = "Keyboard", Quantity = 1, UnitPrice = 45.00 }
                    }
                }
            };
        }

        // Creates a workbook with smart marker ranges that map the nested collections
        private static Workbook CreateTemplateWorkbook()
        {
            // Create a new empty workbook
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells cells = ws.Cells;

            // --- Header for Orders ---
            cells["A1"].PutValue("Order ID");
            cells["B1"].PutValue("Order Date");
            cells["C1"].PutValue("Customer Name");
            cells["D1"].PutValue("Customer Email");

            // --- Smart marker row for each Order ---
            cells["A2"].PutValue("&=Orders.OrderId");
            cells["B2"].PutValue("&=Orders.OrderDate");
            cells["C2"].PutValue("&=Orders.Customer.Name");
            cells["D2"].PutValue("&=Orders.Customer.Email");

            // Define the range that will repeat for each Order
            Aspose.Cells.Range orderRange = cells.CreateRange("A2:D2");
            // (Aspose.Cells automatically treats this as a smart marker range)

            // --- Header for Line Items (will appear under each order) ---
            cells["A4"].PutValue("Product");
            cells["B4"].PutValue("Quantity");
            cells["C4"].PutValue("Unit Price");
            cells["D4"].PutValue("Total");

            // --- Smart marker row for each LineItem ---
            cells["A5"].PutValue("&=Orders.LineItems.ProductName");
            cells["B5"].PutValue("&=Orders.LineItems.Quantity");
            cells["C5"].PutValue("&=Orders.LineItems.UnitPrice");
            cells["D5"].PutValue("&=Orders.LineItems.Total");

            // Define the range for line items
            Aspose.Cells.Range lineItemRange = cells.CreateRange("A5:D5");

            // Simple formatting for readability
            Style headerStyle = wb.CreateStyle();
            headerStyle.Font.IsBold = true;
            headerStyle.HorizontalAlignment = TextAlignmentType.Center;
            foreach (string addr in new[] { "A1:D1", "A4:D4" })
            {
                cells.CreateRange(addr).ApplyStyle(headerStyle, new StyleFlag { All = true });
            }

            // Adjust column widths
            ws.AutoFitColumns();

            return wb;
        }

        // Ensures the directory for the output file exists
        private static void EnsureDirectoryExists(string filePath)
        {
            try
            {
                string? directory = Path.GetDirectoryName(filePath);
                if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                {
                    Directory.CreateDirectory(directory);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to ensure output directory exists: {ex.Message}");
                // Rethrow to let the outer catch handle it
                throw;
            }
        }
    }
}
