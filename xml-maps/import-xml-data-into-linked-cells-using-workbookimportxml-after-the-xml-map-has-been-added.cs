using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Paths for temporary schema (XSD) and data (XML) files
        string xsdPath = Path.Combine(Path.GetTempPath(), "sample.xsd");
        string xmlPath = Path.Combine(Path.GetTempPath(), "sample.xml");
        string outputPath = "ImportedXml.xlsx";

        // Sample XSD defining the structure of the XML data
        string xsdContent = @"<?xml version=""1.0"" encoding=""utf-8""?>
<xs:schema xmlns:xs='http://www.w3.org/2001/XMLSchema'>
  <xs:element name='Products'>
    <xs:complexType>
      <xs:sequence>
        <xs:element name='Product' maxOccurs='unbounded'>
          <xs:complexType>
            <xs:sequence>
              <xs:element name='Name' type='xs:string' />
              <xs:element name='Price' type='xs:decimal' />
            </xs:sequence>
          </xs:complexType>
        </xs:element>
      </xs:sequence>
    </xs:complexType>
  </xs:element>
</xs:schema>";

        // Sample XML data that conforms to the above XSD
        string xmlContent = @"<?xml version=""1.0"" encoding=""utf-8""?>
<Products>
  <Product>
    <Name>Laptop</Name>
    <Price>999.99</Price>
  </Product>
  <Product>
    <Name>Phone</Name>
    <Price>699.99</Price>
  </Product>
  <Product>
    <Name>Tablet</Name>
    <Price>399.99</Price>
  </Product>
</Products>";

        try
        {
            // Write XSD and XML to temporary files
            File.WriteAllText(xsdPath, xsdContent);
            File.WriteAllText(xmlPath, xmlContent);

            // Create a new workbook (initially empty)
            Workbook workbook = new Workbook();

            // Add an XML map based on the XSD file
            int mapIndex = workbook.Worksheets.XmlMaps.Add(xsdPath);
            XmlMap xmlMap = workbook.Worksheets.XmlMaps[mapIndex];
            Console.WriteLine($"XML Map added. Name: {xmlMap.Name}, Root Element: {xmlMap.RootElementName}");

            // Import the XML data into the first worksheet starting at cell A1 (row 0, column 0)
            // The ImportXml method automatically links cells according to the map
            workbook.ImportXml(xmlPath, "Sheet1", 0, 0);
            Console.WriteLine("XML data imported successfully.");

            // Optional: display imported values to verify linking
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Assuming the import creates a table (ListObject) starting at A1,
            // we can iterate over the used range to print values.
            int maxRow = cells.MaxDataRow;
            int maxCol = cells.MaxDataColumn;
            Console.WriteLine("Imported cell values:");
            for (int row = 0; row <= maxRow; row++)
            {
                for (int col = 0; col <= maxCol; col++)
                {
                    Console.Write($"{cells[row, col].StringValue}\t");
                }
                Console.WriteLine();
            }

            // Save the workbook to the desired output file
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
        finally
        {
            // Clean up temporary files
            try { if (File.Exists(xsdPath)) File.Delete(xsdPath); } catch { }
            try { if (File.Exists(xmlPath)) File.Delete(xmlPath); } catch { }
        }
    }
}