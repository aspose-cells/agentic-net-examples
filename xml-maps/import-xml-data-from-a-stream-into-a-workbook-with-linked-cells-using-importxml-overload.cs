using System;
using System.IO;
using Aspose.Cells;
using System.Collections.Generic;

namespace ImportXmlFromStreamDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for temporary files and final output
            string tempXsdPath = Path.Combine(Path.GetTempPath(), "SampleMap.xsd");
            string outputWorkbookPath = Path.Combine(Directory.GetCurrentDirectory(), "ImportedXmlDemo.xlsx");

            // Sample XSD schema that defines the structure of the XML data
            string xsdSchema = @"
<?xml version='1.0' encoding='utf-8'?>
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

            // Sample XML data that conforms to the above XSD
            string xmlData = @"
<?xml version='1.0' encoding='utf-8'?>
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

            // Ensure cleanup of temporary XSD file
            try
            {
                // Write the XSD schema to a temporary file
                File.WriteAllText(tempXsdPath, xsdSchema);
                Console.WriteLine($"XSD schema written to temporary file: {tempXsdPath}");

                // Create a new workbook (empty)
                using (Workbook workbook = new Workbook())
                {
                    // Add the XML map based on the XSD file
                    int mapIndex = workbook.Worksheets.XmlMaps.Add(tempXsdPath);
                    XmlMap xmlMap = workbook.Worksheets.XmlMaps[mapIndex];
                    Console.WriteLine($"XML map added. Map name: {xmlMap.Name}, Root element: {xmlMap.RootElementName}");

                    // Convert XML string to a MemoryStream (required for ImportXml overload)
                    using (MemoryStream xmlStream = new MemoryStream())
                    {
                        using (StreamWriter writer = new StreamWriter(xmlStream))
                        {
                            writer.Write(xmlData);
                            writer.Flush();
                            xmlStream.Position = 0; // Reset position to the beginning
                        }

                        // Import the XML data into the first worksheet starting at cell A1 (row 0, column 0)
                        try
                        {
                            workbook.ImportXml(xmlStream, "Sheet1", 0, 0);
                            Console.WriteLine("XML data imported successfully using ImportXml(Stream, string, int, int).");
                        }
                        catch (Exception importEx)
                        {
                            Console.WriteLine($"Error during ImportXml: {importEx.Message}");
                            return;
                        }
                    }

                    // After import, demonstrate that cells are linked to the XML map
                    Worksheet sheet = workbook.Worksheets["Sheet1"];
                    try
                    {
                        // Query the areas linked to a specific XML path (e.g., /Products/Product/Name)
                        CellArea[] nameAreas = sheet.GetAreasOfXmlMapQuery("/Products/Product/Name", xmlMap);
                        CellArea[] priceAreas = sheet.GetAreasOfXmlMapQuery("/Products/Product/Price", xmlMap);

                        Console.WriteLine("\nLinked cell areas for '/Products/Product/Name':");
                        foreach (CellArea area in nameAreas)
                        {
                            Console.WriteLine($"  Start: ({area.StartRow}, {area.StartColumn})  End: ({area.EndRow}, {area.EndColumn})");
                        }

                        Console.WriteLine("\nLinked cell areas for '/Products/Product/Price':");
                        foreach (CellArea area in priceAreas)
                        {
                            Console.WriteLine($"  Start: ({area.StartRow}, {area.StartColumn})  End: ({area.EndRow}, {area.EndColumn})");
                        }
                    }
                    catch (Exception queryEx)
                    {
                        Console.WriteLine($"Error querying linked cells: {queryEx.Message}");
                    }

                    // Save the workbook to disk
                    try
                    {
                        workbook.Save(outputWorkbookPath, SaveFormat.Xlsx);
                        Console.WriteLine($"\nWorkbook saved successfully to: {outputWorkbookPath}");
                    }
                    catch (Exception saveEx)
                    {
                        Console.WriteLine($"Error saving workbook: {saveEx.Message}");
                    }
                }
            }
            finally
            {
                // Delete the temporary XSD file if it exists
                if (File.Exists(tempXsdPath))
                {
                    try
                    {
                        File.Delete(tempXsdPath);
                        Console.WriteLine($"Temporary XSD file deleted: {tempXsdPath}");
                    }
                    catch (Exception delEx)
                    {
                        Console.WriteLine($"Failed to delete temporary XSD file: {delEx.Message}");
                    }
                }
            }
        }
    }
}