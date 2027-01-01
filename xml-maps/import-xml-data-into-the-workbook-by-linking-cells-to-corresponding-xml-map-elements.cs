using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;   // Required for ListObject and related classes

class Program
{
    static void Main()
    {
        // -----------------------------------------------------------------
        // 1. Prepare sample XML schema (XSD) and XML data in temporary files.
        // -----------------------------------------------------------------
        string xsdContent = @"<?xml version='1.0' encoding='utf-8'?>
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

        string xmlContent = @"<?xml version='1.0' encoding='utf-8'?>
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

        // Write to temporary files (these files are deleted at the end of the program)
        string tempFolder = Path.Combine(Path.GetTempPath(), "AsposeXmlMapDemo");
        Directory.CreateDirectory(tempFolder);
        string xsdPath = Path.Combine(tempFolder, "Products.xsd");
        string xmlPath = Path.Combine(tempFolder, "Products.xml");
        File.WriteAllText(xsdPath, xsdContent);
        File.WriteAllText(xmlPath, xmlContent);

        try
        {
            // -----------------------------------------------------------------
            // 2. Create a new workbook and add an XML map based on the XSD.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();

            // Ensure the XSD file exists before adding the map.
            if (!File.Exists(xsdPath))
                throw new FileNotFoundException("XSD file not found.", xsdPath);

            int mapIndex = workbook.Worksheets.XmlMaps.Add(xsdPath);
            XmlMap xmlMap = workbook.Worksheets.XmlMaps[mapIndex];

            Console.WriteLine($"XML Map added. Name: {xmlMap.Name}, Root element: {xmlMap.RootElementName}");

            // -----------------------------------------------------------------
            // 3. Import the XML data into the first worksheet.
            // -----------------------------------------------------------------
            if (!File.Exists(xmlPath))
                throw new FileNotFoundException("XML file not found.", xmlPath);

            string sheetName = workbook.Worksheets[0].Name; // default "Sheet1"
            workbook.ImportXml(xmlPath, sheetName, 0, 0);   // start at A1 (row 0, col 0)

            // Save intermediate workbook to verify import (optional)
            string intermediatePath = Path.Combine(tempFolder, "ImportedXml.xlsx");
            workbook.Save(intermediatePath, SaveFormat.Xlsx);
            Console.WriteLine($"XML data imported and saved to: {intermediatePath}");

            // -----------------------------------------------------------------
            // 4. Create a ListObject (Excel table) that is linked to the XML map.
            // -----------------------------------------------------------------
            Worksheet ws = workbook.Worksheets[0];

            // Add a ListObject linked to the previously created XmlMap.
            // Overload: Add(string name, string source, bool hasHeaders)
            // 'source' is the name of the XmlMap to which the table will be linked.
            int listObjectIndex = ws.ListObjects.Add("ProductsTable", xmlMap.Name, true);
            ListObject listObject = ws.ListObjects[listObjectIndex];

            // Verify the link by retrieving the map from the ListObject.
            XmlMap linkedMap = listObject.XmlMap;
            if (linkedMap != null)
            {
                Console.WriteLine($"ListObject 'ProductsTable' is linked to XML map '{linkedMap.Name}'.");
            }
            else
            {
                Console.WriteLine("ListObject 'ProductsTable' is NOT linked to any XML map.");
            }

            // -----------------------------------------------------------------
            // 5. Demonstrate updating the XML source and refreshing the linked cells.
            // -----------------------------------------------------------------
            string updatedXmlContent = @"<?xml version='1.0' encoding='utf-8'?>
<Products>
  <Product>
    <Name>Laptop</Name>
    <Price>899.99</Price> <!-- price reduced -->
  </Product>
  <Product>
    <Name>Phone</Name>
    <Price>649.99</Price>
  </Product>
  <Product>
    <Name>Tablet</Name>
    <Price>379.99</Price>
  </Product>
</Products>";
            File.WriteAllText(xmlPath, updatedXmlContent);

            // Re‑import the updated XML into the same location.
            workbook.ImportXml(xmlPath, sheetName, 0, 0);
            Console.WriteLine("XML data re‑imported after modification.");

            // Save final workbook.
            string finalPath = Path.Combine(tempFolder, "FinalLinkedWorkbook.xlsx");
            workbook.Save(finalPath, SaveFormat.Xlsx);
            Console.WriteLine($"Final workbook saved to: {finalPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
        finally
        {
            // Clean up temporary files (optional – comment out if you want to inspect them)
            try
            {
                if (Directory.Exists(tempFolder))
                {
                    Directory.Delete(tempFolder, true);
                }
            }
            catch
            {
                // Ignored – files may be locked if opened in Excel.
            }
        }
    }
}