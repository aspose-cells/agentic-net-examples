using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Path for the output workbook
        const string outputPath = "MappedRangeCleared.xlsx";

        // Sample XML data (simple list of products)
        string xmlData = @"
<Products>
    <Product>
        <Name>Apple</Name>
        <Price>1.20</Price>
    </Product>
    <Product>
        <Name>Banana</Name>
        <Price>0.80</Price>
    </Product>
</Products>";

        // XML schema that defines the structure of the above XML
        string xmlSchema = @"
<xs:schema xmlns:xs='http://www.w3.org/2001/XMLSchema'>
  <xs:element name='Products'>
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

        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Add the XML map to the workbook (this does NOT import data yet)
            int mapIndex = workbook.Worksheets.XmlMaps.Add(xmlSchema);
            XmlMap xmlMap = workbook.Worksheets.XmlMaps[mapIndex];

            // Import the XML data into the first worksheet starting at cell A1
            using (MemoryStream xmlStream = new MemoryStream())
            using (StreamWriter writer = new StreamWriter(xmlStream))
            {
                writer.Write(xmlData);
                writer.Flush();
                xmlStream.Position = 0; // Reset stream position before reading

                workbook.ImportXml(xmlStream, "Sheet1", 0, 0);
                Console.WriteLine("XML data imported successfully.");
            }

            Worksheet sheet = workbook.Worksheets[0];

            // Display values before clearing (for verification)
            Console.WriteLine("Values before clearing:");
            Console.WriteLine($"A2: {sheet.Cells[1, 0].StringValue}");
            Console.WriteLine($"B2: {sheet.Cells[1, 1].StringValue}");
            Console.WriteLine($"A3: {sheet.Cells[2, 0].StringValue}");
            Console.WriteLine($"B3: {sheet.Cells[2, 1].StringValue}");

            // Clear the mapped range while preserving the XML map linkage.
            // ClearContents(startRow, startColumn, totalRows, totalColumns) clears only the values.
            sheet.Cells.ClearContents(1, 0, 2, 2); // Clears A2:B3

            // Verify that cells are now empty but the map still exists
            Console.WriteLine("\nValues after clearing:");
            Console.WriteLine($"A2: '{sheet.Cells[1, 0].StringValue}'");
            Console.WriteLine($"B2: '{sheet.Cells[1, 1].StringValue}'");
            Console.WriteLine($"A3: '{sheet.Cells[2, 0].StringValue}'");
            Console.WriteLine($"B3: '{sheet.Cells[2, 1].StringValue}'");

            // Export the (now empty) XML using the same map to demonstrate that the linkage is preserved.
            workbook.ExportXml(xmlMap.Name, "ExportedAfterClear.xml");
            Console.WriteLine("\nExported XML after clearing (should contain empty elements) to ExportedAfterClear.xml");

            // Save the workbook to inspect the cleared cells visually if needed
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"\nWorkbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}