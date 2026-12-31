using System;
using System.IO;
using System.Linq;
using System.Xml.Linq;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotExample
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the XML file that contains the orders data.
            string xmlFilePath = "Orders.xml";

            if (!File.Exists(xmlFilePath))
            {
                Console.WriteLine($"Error: XML file '{xmlFilePath}' not found.");
                return;
            }

            try
            {
                // Load the XML content.
                XDocument xDoc = XDocument.Load(xmlFilePath);
                var orders = xDoc.Descendants("Order").ToList();

                if (!orders.Any())
                {
                    Console.WriteLine("No <Order> elements found in the XML file.");
                    return;
                }

                // Create a new workbook.
                Workbook workbook = new Workbook();

                // Get the first worksheet where we will import the XML data.
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "OrdersData";

                // Write header row based on the first order element's child names.
                var headerNames = orders.First().Elements().Select(e => e.Name.LocalName).ToList();
                for (int c = 0; c < headerNames.Count; c++)
                {
                    sheet.Cells[0, c].PutValue(headerNames[c]);
                }

                // Write order data.
                for (int r = 0; r < orders.Count; r++)
                {
                    var elements = orders[r].Elements().ToList();
                    for (int c = 0; c < elements.Count; c++)
                    {
                        sheet.Cells[r + 1, c].PutValue(elements[c].Value);
                    }
                }

                // Determine the imported data range.
                int startRow = 0;
                int startColumn = 0;
                int endRow = orders.Count; // includes header
                int endColumn = headerNames.Count - 1;

                string startCell = CellsHelper.CellIndexToName(startRow, startColumn);
                string endCell = CellsHelper.CellIndexToName(endRow, endColumn);
                string sourceRange = $"{startCell}:{endCell}";

                // Destination cell where the pivot table will be placed.
                string destinationCell = "E3";

                // Add the pivot table.
                int pivotIndex = sheet.PivotTables.Add(sourceRange, destinationCell, "OrdersPivot");
                PivotTable pivot = sheet.PivotTables[pivotIndex];

                // Configure the pivot table fields.
                // Assuming the XML contains fields named "Customer", "Amount", and "OrderID".
                // Adjust field names if they differ.
                if (headerNames.Contains("Customer"))
                    pivot.AddFieldToArea(PivotFieldType.Row, "Customer");

                if (headerNames.Contains("Amount"))
                {
                    pivot.AddFieldToArea(PivotFieldType.Data, "Amount");
                    // Set a friendly name and number format for the data field.
                    if (pivot.DataFields.Count > 0)
                    {
                        pivot.DataFields[0].DisplayName = "Total Amount";
                        pivot.DataFields[0].NumberFormat = "#,##0.00";
                    }
                }

                // Optional: add OrderID as a column field if present.
                if (headerNames.Contains("OrderID"))
                    pivot.AddFieldToArea(PivotFieldType.Column, "OrderID");

                // Apply a built‑in pivot table style.
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                // Refresh and calculate the pivot table data.
                pivot.RefreshData();
                pivot.CalculateData();

                // Save the workbook.
                string outputPath = "OrdersPivotReport.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Pivot table created successfully and saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}