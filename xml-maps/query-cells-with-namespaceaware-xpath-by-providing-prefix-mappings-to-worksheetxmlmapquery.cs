using System;
using System.Collections;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet worksheet = workbook.Worksheets[0];

        // Sample XML that uses a namespace prefix (ns1)
        string xml = @"<?xml version='1.0' encoding='UTF-8'?>
<ns1:Root xmlns:ns1='http://example.com'>
    <ns1:Data>
        <ns1:Item>Value1</ns1:Item>
        <ns1:Item>Value2</ns1:Item>
    </ns1:Data>
</ns1:Root>";

        // Import the XML into the worksheet.
        // This creates an XmlMap automatically.
        workbook.ImportXml(xml, "Sheet1", 0, 0);

        // Verify that an XmlMap was created
        if (workbook.Worksheets.XmlMaps.Count == 0)
        {
            Console.WriteLine("No XML map was created from the supplied XML.");
            return;
        }

        // Get the first (and only) XmlMap
        XmlMap xmlMap = workbook.Worksheets.XmlMaps[0];

        // Namespace‑aware XPath expression. The prefix (ns1) is defined in the XML.
        string xpath = "/ns1:Root/ns1:Data/ns1:Item";

        // Preferred API (non‑obsolete) to query cell areas linked to the XPath.
        // Returns an array of CellArea objects; each area may span multiple cells.
        CellArea[] areas = worksheet.GetAreasOfXmlMapQuery(xpath, xmlMap);

        if (areas == null || areas.Length == 0)
        {
            Console.WriteLine($"No cells are mapped to the XPath '{xpath}'.");
        }
        else
        {
            Console.WriteLine($"Found {areas.Length} mapped cell area(s) for XPath '{xpath}':");
            foreach (CellArea area in areas)
            {
                // Iterate through each cell in the area and output its address/value.
                for (int row = area.StartRow; row <= area.EndRow; row++)
                {
                    for (int col = area.StartColumn; col <= area.EndColumn; col++)
                    {
                        Cell cell = worksheet.Cells[row, col];
                        Console.WriteLine($"Cell {cell.Name}: \"{cell.StringValue}\"");
                    }
                }
            }
        }

        // Save the workbook so you can inspect the mapping in Excel if desired.
        try
        {
            workbook.Save("XmlMapQueryResult.xlsx");
            Console.WriteLine("Workbook saved as XmlMapQueryResult.xlsx");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error saving workbook: {ex.Message}");
        }
    }
}