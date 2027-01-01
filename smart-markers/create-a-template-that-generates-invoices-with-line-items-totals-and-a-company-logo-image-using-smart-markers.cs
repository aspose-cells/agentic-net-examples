// Title: Generate an Excel invoice with company logo, line items and totals using Aspose.Cells Smart Markers in C#
// Common Searches: C# Aspose.Cells example to create an invoice Excel file with a logo and line‑item table using smart markers | How to bind DataTable collections to smart markers for dynamic invoice rows in Aspose.Cells | Insert a PNG image into an Excel worksheet and calculate the invoice total with a SUM formula using Aspose.Cells C# | Using WorkbookDesigner to process smart markers for invoice generation in C# | Auto‑fit columns and save a generated invoice as .xlsx with Aspose.Cells
// Tags: insert picture into Excel worksheet using Aspose.Cells | bind DataTable to WorkbookDesigner smart markers | generate invoice line items with smart markers | apply SUM formula for column totals in Aspose.Cells | auto‑fit columns after workbook generation | save generated invoice as Xlsx with Aspose.Cells

using System;
using System.Data;
using System.IO;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace InvoiceGenerator
{
    // The sample creates an Excel invoice by building a new Workbook, adding a company logo image, writing static company details, and placing smart markers for invoice header fields and a collection of line items. It populates two DataTables (invoice header and items, with a calculated LineTotal column), binds them to a WorkbookDesigner, and processes the smart markers to expand rows. A SUM formula is inserted to compute the total, formulas are recalculated, columns are auto‑fitted, and the workbook is saved as GeneratedInvoice.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the company logo image (must exist in the same folder as the executable)
                string logoPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "logo.png");
                if (!File.Exists(logoPath))
                {
                    Console.WriteLine($"Error: Logo image not found at '{logoPath}'. Place a PNG/JPG file named 'logo.png' in the executable directory.");
                    return;
                }

                // -----------------------------------------------------------------
                // 1. Create a new workbook that will serve as the invoice template
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Invoice";

                // -------------------------------------------------
                // 2. Insert the company logo at the top-left corner
                // -------------------------------------------------
                // AddPicture overload expects a Stream in this version of Aspose.Cells
                using (FileStream imgStream = new FileStream(logoPath, FileMode.Open, FileAccess.Read))
                {
                    sheet.Shapes.AddPicture(0, 0, 5, 5, imgStream);
                }

                // -------------------------------------------------
                // 3. Add static labels and smart markers for invoice header
                // -------------------------------------------------
                Cells cells = sheet.Cells;

                // Company information (static)
                cells["A1"].PutValue("Acme Corporation");
                cells["A2"].PutValue("123 Business Rd.");
                cells["A3"].PutValue("Metropolis, XY 12345");
                cells["A4"].PutValue("Phone: (555) 123‑4567");

                // Invoice header with smart markers
                cells["E1"].PutValue("Invoice #:");
                cells["F1"].PutValue("&=Invoice.InvoiceNumber"); // Smart marker
                cells["E2"].PutValue("Date:");
                cells["F2"].PutValue("&=Invoice.InvoiceDate");   // Smart marker
                cells["E3"].PutValue("Customer:");
                cells["F3"].PutValue("&=Invoice.CustomerName"); // Smart marker

                // -------------------------------------------------
                // 4. Define the table header for line items
                // -------------------------------------------------
                int startRow = 6; // Row index (0‑based) where the table starts
                cells[startRow, 0].PutValue("Item");
                cells[startRow, 1].PutValue("Quantity");
                cells[startRow, 2].PutValue("Unit Price");
                cells[startRow, 3].PutValue("Line Total");

                // Apply a simple style to the header
                Style headerStyle = workbook.CreateStyle();
                headerStyle.Font.IsBold = true;
                headerStyle.ForegroundColor = Color.LightGray;
                headerStyle.Pattern = BackgroundType.Solid;
                for (int col = 0; col <= 3; col++)
                {
                    cells[startRow, col].SetStyle(headerStyle);
                }

                // -------------------------------------------------
                // 5. Insert smart markers for the collection of line items
                // -------------------------------------------------
                int dataStartRow = startRow + 1; // Row where the first data row will appear after processing

                cells[dataStartRow, 0].PutValue("&=Items.ItemName");
                cells[dataStartRow, 1].PutValue("&=Items.Quantity");
                cells[dataStartRow, 2].PutValue("&=Items.UnitPrice");
                cells[dataStartRow, 3].PutValue("&=Items.LineTotal");

                // -------------------------------------------------
                // 6. Add a placeholder total label (will be moved later)
                // -------------------------------------------------
                int placeholderTotalRow = dataStartRow + 20;
                cells[placeholderTotalRow, 2].PutValue("Total:");

                // -------------------------------------------------
                // 7. Prepare data sources (DataTables)
                // -------------------------------------------------
                // Invoice header data
                DataTable invoiceTable = new DataTable("Invoice");
                invoiceTable.Columns.Add("InvoiceNumber", typeof(string));
                invoiceTable.Columns.Add("InvoiceDate", typeof(string));
                invoiceTable.Columns.Add("CustomerName", typeof(string));

                DataRow invRow = invoiceTable.NewRow();
                invRow["InvoiceNumber"] = "INV-1001";
                invRow["InvoiceDate"] = DateTime.Today.ToString("yyyy-MM-dd");
                invRow["CustomerName"] = "John Doe";
                invoiceTable.Rows.Add(invRow);

                // Line items data
                DataTable itemsTable = new DataTable("Items");
                itemsTable.Columns.Add("ItemName", typeof(string));
                itemsTable.Columns.Add("Quantity", typeof(int));
                itemsTable.Columns.Add("UnitPrice", typeof(double));
                itemsTable.Columns.Add("LineTotal", typeof(double), "Quantity * UnitPrice"); // calculated column

                // Sample items
                itemsTable.Rows.Add("Widget A", 3, 19.99);
                itemsTable.Rows.Add("Widget B", 2, 34.50);
                itemsTable.Rows.Add("Service C", 1, 120.00);

                // -------------------------------------------------
                // 8. Use WorkbookDesigner to bind data and process smart markers
                // -------------------------------------------------
                WorkbookDesigner designer = new WorkbookDesigner(workbook);
                designer.SetDataSource(invoiceTable);
                designer.SetDataSource(itemsTable);
                designer.Process(); // Expands smart markers and fills data

                // -------------------------------------------------
                // 9. Adjust the total formula to sum the generated line totals
                // -------------------------------------------------
                int itemsCount = itemsTable.Rows.Count;
                int firstItemRow = dataStartRow;                 // First data row after processing
                int lastItemRow = firstItemRow + itemsCount - 1; // Last data row

                int totalRow = lastItemRow + 1;
                cells[totalRow, 2].PutValue("Total:");
                // Column D (index 3) contains line totals
                string totalFormula = $"=SUM(D{firstItemRow + 1}:D{lastItemRow + 1})";
                cells[totalRow, 3].Formula = totalFormula;

                // Recalculate formulas
                workbook.CalculateFormula();

                // -------------------------------------------------
                // 10. Auto‑fit columns for better appearance
                // -------------------------------------------------
                sheet.AutoFitColumns();

                // -------------------------------------------------
                // 11. Save the generated invoice
                // -------------------------------------------------
                string outputPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "GeneratedInvoice.xlsx");
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Invoice generated successfully: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while generating the invoice:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
