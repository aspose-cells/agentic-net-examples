// Title: Generate an Excel pivot table from XML /Orders/Order data using Aspose.Cells for .NET (C#)
// Common Searches: how to create a pivot table from XML orders using Aspose.Cells C# | Aspose.Cells C# example reading XML and building a pivot table | populate Excel worksheet from XML and add a pivot table with Aspose.Cells | C# code to map /Orders/Order elements to an Excel pivot table | Aspose.Cells pivot table from XML string sample
// Tags: Aspose.Cells create pivot table from XML | C# pivot table from XML data | Excel pivot table using Aspose.Cells API | XML map to worksheet Aspose.Cells | PivotTableStyleMedium9 styling Aspose.Cells

using System;
using System.IO;
using System.Xml.Linq;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotFromXml
{
    // The sample parses an XML string containing <Order> elements, writes Customer, OrderDate, and Amount columns to a worksheet, defines the used range, adds a pivot table at E3, sets Customer as the row field and Amount as the data field with a total amount label and number format, applies the built‑in PivotTableStyleMedium9, refreshes and calculates the pivot, and saves the workbook as PivotFromXml.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            const string outputFile = "PivotFromXml.xlsx";

            // Sample XML data
            string xmlData = @"
<Orders>
    <Order>
        <Customer>Acme Corp</Customer>
        <OrderDate>2023-01-15</OrderDate>
        <Amount>1250.50</Amount>
    </Order>
    <Order>
        <Customer>Beta Ltd</Customer>
        <OrderDate>2023-01-20</OrderDate>
        <Amount>980.00</Amount>
    </Order>
    <Order>
        <Customer>Acme Corp</Customer>
        <OrderDate>2023-02-05</OrderDate>
        <Amount>760.75</Amount>
    </Order>
    <Order>
        <Customer>Gamma Inc</Customer>
        <OrderDate>2023-02-12</OrderDate>
        <Amount>1430.20</Amount>
    </Order>
    <Order>
        <Customer>Beta Ltd</Customer>
        <OrderDate>2023-03-03</OrderDate>
        <Amount>1125.00</Amount>
    </Order>
</Orders>";

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Write column headers
                sheet.Cells["A1"].PutValue("Customer");
                sheet.Cells["B1"].PutValue("OrderDate");
                sheet.Cells["C1"].PutValue("Amount");

                // 3. Parse XML and fill data rows starting from A2
                XDocument doc = XDocument.Parse(xmlData);
                int rowIndex = 1; // zero‑based index for row 2 (A2)
                foreach (XElement order in doc.Root.Elements("Order"))
                {
                    string customer = order.Element("Customer")?.Value ?? string.Empty;
                    string orderDate = order.Element("OrderDate")?.Value ?? string.Empty;
                    string amount = order.Element("Amount")?.Value ?? string.Empty;

                    sheet.Cells[rowIndex, 0].PutValue(customer);
                    sheet.Cells[rowIndex, 1].PutValue(DateTime.Parse(orderDate));
                    sheet.Cells[rowIndex, 2].PutValue(double.Parse(amount));
                    rowIndex++;
                }

                // 4. Determine the used range for the pivot source
                int lastRow = sheet.Cells.MaxDataRow;      // zero‑based
                int lastCol = sheet.Cells.MaxDataColumn;   // zero‑based
                string sourceRange = $"A1:{CellIndexToName(lastRow, lastCol)}";

                // 5. Add a pivot table at E3 (cell address)
                int pivotIndex = sheet.PivotTables.Add(sourceRange, "E3", "PivotTable1");
                PivotTable pivot = sheet.PivotTables[pivotIndex];

                // 6. Configure fields: Row = Customer (field 0), Data = Amount (field 2)
                pivot.AddFieldToArea(PivotFieldType.Row, 0);
                pivot.AddFieldToArea(PivotFieldType.Data, 2);

                // 7. Set display name and number format for the data field
                pivot.DataFields[0].DisplayName = "Total Amount";
                pivot.DataFields[0].NumberFormat = "#,##0.00";

                // 8. Apply a built‑in style
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                // 9. Refresh and calculate the pivot table
                pivot.RefreshData();
                pivot.CalculateData();

                // 10. Ensure output directory exists and save the workbook
                string outputPath = Path.GetFullPath(outputFile);
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Pivot table created successfully and saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }

        // Helper to convert zero‑based row/column indexes to Excel cell name (e.g., 0,0 => A1)
        private static string CellIndexToName(int rowIndex, int columnIndex)
        {
            string columnName = string.Empty;
            int dividend = columnIndex + 1;
            while (dividend > 0)
            {
                int modulo = (dividend - 1) % 26;
                columnName = Convert.ToChar('A' + modulo) + columnName;
                dividend = (dividend - modulo) / 26;
            }
            return $"{columnName}{rowIndex + 1}";
        }
    }
}
