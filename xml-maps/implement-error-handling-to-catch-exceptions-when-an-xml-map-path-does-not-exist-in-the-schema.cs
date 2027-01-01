using System;
using Aspose.Cells;
using Aspose.Cells.Tables;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Simple XML schema (XSD) as a string
            string xmlSchema = @"<?xml version='1.0' encoding='utf-8'?>
<xs:schema xmlns:xs='http://www.w3.org/2001/XMLSchema'>
  <xs:element name='Catalog'>
    <xs:complexType>
      <xs:sequence>
        <xs:element name='Product' maxOccurs='unbounded'>
          <xs:complexType>
            <xs:sequence>
              <xs:element name='Name' type='xs:string'/>
              <xs:element name='Price' type='xs:decimal'/>
            </xs:sequence>
          </xs:complexType>
        </xs:element>
      </xs:sequence>
    </xs:complexType>
  </xs:element>
</xs:schema>";

            // Add the XML map to the workbook (overload that accepts only the schema string)
            int mapIndex = workbook.Worksheets.XmlMaps.Add(xmlSchema);
            XmlMap xmlMap = workbook.Worksheets.XmlMaps[mapIndex];
            xmlMap.Name = "CatalogMap";

            // Populate worksheet with data matching the schema
            worksheet.Cells["A1"].PutValue("Name");
            worksheet.Cells["B1"].PutValue("Price");
            worksheet.Cells["A2"].PutValue("Apple");
            worksheet.Cells["B2"].PutValue(1.20);
            worksheet.Cells["A3"].PutValue("Banana");
            worksheet.Cells["B3"].PutValue(0.80);

            // Create a table (ListObject) – the map will be used for querying later
            ListObjectCollection tables = worksheet.ListObjects;
            int tableIdx = tables.Add(0, 0, 2, 1, true);
            ListObject table = tables[tableIdx];
            table.DisplayName = "ProductTable";

            // Paths to query: one exists, one does not
            string existingPath = "/Catalog/Product/Name";
            string nonExistingPath = "/Catalog/Product/Description";

            Console.WriteLine("=== Querying existing path ===");
            QueryXmlMapPath(worksheet, existingPath, xmlMap);

            Console.WriteLine("\n=== Querying non‑existing path ===");
            QueryXmlMapPath(worksheet, nonExistingPath, xmlMap);
        }
        catch (Exception ex)
        {
            // Unexpected errors in the main flow
            Console.WriteLine($"Fatal error: {ex.Message}");
        }
    }

    /// <summary>
    /// Queries a worksheet for cell areas linked to a specific XML map path.
    /// Handles the case where the path is not present in the schema.
    /// </summary>
    static void QueryXmlMapPath(Worksheet ws, string path, XmlMap xmlMap)
    {
        try
        {
            // Preferred (non‑obsolete) API to obtain mapped cell areas
            CellArea[] areas = ws.GetAreasOfXmlMapQuery(path, xmlMap);

            // If no areas are returned, the path does not exist in the schema
            if (areas == null || areas.Length == 0)
            {
                throw new ArgumentException($"The XML map path '{path}' does not exist in the schema.");
            }

            Console.WriteLine($"Path '{path}' found in {areas.Length} area(s):");
            foreach (CellArea area in areas)
            {
                Console.WriteLine($"  StartRow={area.StartRow}, StartColumn={area.StartColumn}, " +
                                  $"EndRow={area.EndRow}, EndColumn={area.EndColumn}");
            }
        }
        catch (ArgumentException argEx)
        {
            // Specific handling for path‑not‑found scenarios
            Console.WriteLine($"Argument error: {argEx.Message}");
        }
        catch (Exception ex)
        {
            // General catch‑all for any other Aspose.Cells or runtime exceptions
            Console.WriteLine($"Unexpected error while querying path '{path}': {ex.Message}");
        }
    }
}