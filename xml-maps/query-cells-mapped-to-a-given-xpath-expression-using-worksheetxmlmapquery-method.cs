using System;
using System.Collections;
using Aspose.Cells;

namespace XmlMapQueryDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Initialize a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Sample XML data with a namespace
            string xml = @"<?xml version='1.0' encoding='UTF-8'?>
                <ns1:Root xmlns:ns1='http://example.com'>
                    <ns1:Data>
                        <ns1:Item>Value1</ns1:Item>
                        <ns1:Item>Value2</ns1:Item>
                    </ns1:Data>
                </ns1:Root>";

            try
            {
                // Import the XML into the worksheet.
                // This creates an XML map and links the XML elements to cells.
                // The data will be placed starting at cell A1 (row 0, column 0).
                workbook.ImportXml(xml, "Sheet1", 0, 0);
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error importing XML: " + ex.Message);
                return;
            }

            // Ensure that at least one XML map was created
            if (workbook.Worksheets.XmlMaps.Count == 0)
            {
                Console.WriteLine("No XML maps were created from the imported XML.");
                return;
            }

            // Retrieve the first (and only) XmlMap created by ImportXml
            XmlMap xmlMap = workbook.Worksheets.XmlMaps[0];

            // Define the XPath expression we want to query.
            // Note: The namespace prefix must match the one defined in the XML.
            string xpath = "/ns1:Root/ns1:Data/ns1:Item";

            // Use the obsolete XmlMapQuery method to get the cell areas linked to the XPath.
            // The method returns an ArrayList of CellArea objects.
            ArrayList cellAreas;
            try
            {
                cellAreas = worksheet.XmlMapQuery(xpath, xmlMap);
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error executing XmlMapQuery: " + ex.Message);
                return;
            }

            // Output the results
            if (cellAreas == null || cellAreas.Count == 0)
            {
                Console.WriteLine($"No cells are mapped to the XPath '{xpath}'.");
            }
            else
            {
                Console.WriteLine($"Cells mapped to XPath '{xpath}':");
                foreach (object obj in cellAreas)
                {
                    if (obj is CellArea area)
                    {
                        // The mapping may cover a range; iterate through each cell in the area.
                        for (int row = area.StartRow; row <= area.EndRow; row++)
                        {
                            for (int col = area.StartColumn; col <= area.EndColumn; col++)
                            {
                                Cell cell = worksheet.Cells[row, col];
                                Console.WriteLine($" - Row {row + 1}, Column {col + 1} (Address {cell.Name}): \"{cell.StringValue}\"");
                            }
                        }
                    }
                }
            }

            // Save the workbook to verify the mapping visually (optional)
            string outputPath = "XmlMapQueryResult.xlsx";
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error saving workbook: " + ex.Message);
            }
        }
    }
}