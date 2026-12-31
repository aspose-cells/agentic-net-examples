using System;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace XmlMapUpdateDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Sample XML data
                string xmlData = @"<?xml version='1.0' encoding='UTF-8'?>
<Data>
    <Item>
        <Name>Apple</Name>
        <Value>100</Value>
    </Item>
    <Item>
        <Name>Banana</Name>
        <Value>150</Value>
    </Item>
</Data>";

                // Sample XML schema (XSD) that defines the structure of the XML above
                string xmlSchema = @"<xs:schema xmlns:xs='http://www.w3.org/2001/XMLSchema'>
  <xs:element name='Data'>
    <xs:complexType>
      <xs:sequence>
        <xs:element name='Item' maxOccurs='unbounded'>
          <xs:complexType>
            <xs:sequence>
              <xs:element name='Name' type='xs:string'/>
              <xs:element name='Value' type='xs:integer'/>
            </xs:sequence>
          </xs:complexType>
        </xs:element>
      </xs:sequence>
    </xs:complexType>
  </xs:element>
</xs:schema>";

                // Create a new workbook
                Workbook workbook = new Workbook();

                // Add the XML map to the workbook using the schema
                int mapIndex = workbook.Worksheets.XmlMaps.Add(xmlSchema);
                XmlMap xmlMap = workbook.Worksheets.XmlMaps[mapIndex];

                // Import the XML data into the workbook.
                // This creates a ListObject (table) that is linked to the XmlMap.
                workbook.ImportXml(xmlData, "Sheet1", 0, 0);

                // Access the first worksheet (the one where the XML was imported)
                Worksheet worksheet = workbook.Worksheets["Sheet1"];

                // Retrieve the ListObject that was created by the import operation
                if (worksheet.ListObjects.Count == 0)
                {
                    Console.WriteLine("No ListObject was created from the XML import.");
                    return;
                }

                ListObject listObject = worksheet.ListObjects[0];

                // Display original values
                Console.WriteLine("Original XML-derived values:");
                for (int row = 1; row <= listObject.EndRow; row++)
                {
                    string name = worksheet.Cells[row, listObject.StartColumn].StringValue;
                    string value = worksheet.Cells[row, listObject.StartColumn + 1].StringValue;
                    Console.WriteLine($"Row {row}: Name = {name}, Value = {value}");
                }

                // ------------------------------------------------------------
                // Update values in the mapped cells.
                // Changes made here will be reflected when we export the XML.
                // ------------------------------------------------------------

                // Example: Change the first item's name from "Apple" to "Orange"
                int firstDataRow = listObject.StartRow + 1; // Header row is at StartRow
                worksheet.Cells[firstDataRow, listObject.StartColumn].PutValue("Orange");

                // Example: Increase the second item's value by 50
                int secondDataRow = firstDataRow + 1;
                int valueColumn = listObject.StartColumn + 1;
                int currentValue = worksheet.Cells[secondDataRow, valueColumn].IntValue;
                worksheet.Cells[secondDataRow, valueColumn].PutValue(currentValue + 50);

                // Display updated values
                Console.WriteLine("\nUpdated values before exporting XML:");
                for (int row = 1; row <= listObject.EndRow; row++)
                {
                    string name = worksheet.Cells[row, listObject.StartColumn].StringValue;
                    string value = worksheet.Cells[row, listObject.StartColumn + 1].StringValue;
                    Console.WriteLine($"Row {row}: Name = {name}, Value = {value}");
                }

                // Export the modified data back to an XML file using the same map name
                string outputXmlPath = "UpdatedData.xml";
                workbook.ExportXml(xmlMap.Name, outputXmlPath);
                Console.WriteLine($"\nUpdated XML has been exported to: {outputXmlPath}");

                // Optionally, save the workbook to inspect the table and mapping
                workbook.Save("WorkbookWithXmlMap.xlsx", SaveFormat.Xlsx);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}