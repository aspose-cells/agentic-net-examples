using System;
using Aspose.Cells;
using System.Collections.Generic;

namespace XmlMapAreaFilterDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Sample XML data containing multiple Item elements.
                // Each Item has Name and Price elements.
                string xmlData = @"<?xml version='1.0' encoding='UTF-8'?>
<Root>
    <Item>
        <Name>Apple</Name>
        <Price>10</Price>
    </Item>
    <Item>
        <Name>Banana</Name>
        <Price>20</Price>
    </Item>
    <Item>
        <Name>Cherry</Name>
        <Price>30</Price>
    </Item>
</Root>";

                // Create a new workbook.
                Workbook workbook = new Workbook();

                // Import the XML data into the first worksheet.
                // This automatically creates an XmlMap and maps the XML elements to cells.
                // The data will start at cell A1.
                workbook.ImportXml(xmlData, "Sheet1", 0, 0);

                // Retrieve the first worksheet and the XmlMap that was created.
                Worksheet worksheet = workbook.Worksheets[0];
                if (workbook.Worksheets.XmlMaps.Count == 0)
                {
                    Console.WriteLine("No XML maps were created. Exiting.");
                    return;
                }
                XmlMap xmlMap = workbook.Worksheets.XmlMaps[0];

                // Define an XPath expression that selects Item elements where Price > 15.
                // This will match the Banana and Cherry rows.
                string xpath = "/Root/Item[Price>15]";

                // Query the worksheet for cell areas that are mapped to the specified XPath.
                // GetAreasOfXmlMapQuery returns an array of CellArea structs.
                CellArea[] mappedAreas = worksheet.GetAreasOfXmlMapQuery(xpath, xmlMap);

                if (mappedAreas == null || mappedAreas.Length == 0)
                {
                    Console.WriteLine($"No cells are mapped to the XPath '{xpath}'.");
                }
                else
                {
                    Console.WriteLine($"Found {mappedAreas.Length} mapped area(s) for XPath '{xpath}':");

                    // Process each matched area.
                    foreach (CellArea area in mappedAreas)
                    {
                        // For this example, each Item is mapped to a 2‑column range:
                        // Column 0 -> Name, Column 1 -> Price.
                        int startRow = area.StartRow;
                        int startColumn = area.StartColumn;

                        // Read current values.
                        string name = worksheet.Cells[startRow, startColumn].StringValue;
                        double price = worksheet.Cells[startRow, startColumn + 1].DoubleValue;

                        Console.WriteLine($"Item: {name}, Original Price: {price}");

                        // Modify the price (e.g., apply a discount or markup).
                        double newPrice = price + 5.0;
                        worksheet.Cells[startRow, startColumn + 1].PutValue(newPrice);

                        Console.WriteLine($"Item: {name}, Updated Price: {newPrice}");
                    }
                }

                // Save the modified workbook.
                string outputPath = "FilteredXmlMapDemo.xlsx";
                try
                {
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error saving workbook: {ex.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}