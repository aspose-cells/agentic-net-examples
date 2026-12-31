using System;
using System.Reflection;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace XmlMapRangeMappingDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate sample data (range A1:B3)
                worksheet.Cells["A1"].PutValue("Name");
                worksheet.Cells["B1"].PutValue("Value");
                worksheet.Cells["A2"].PutValue("Item1");
                worksheet.Cells["B2"].PutValue(100);
                worksheet.Cells["A3"].PutValue("Item2");
                worksheet.Cells["B3"].PutValue(200);

                // XML schema that matches the data structure
                string xmlSchema = @"
                    <xs:schema xmlns:xs='http://www.w3.org/2001/XMLSchema'>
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

                // Add the XML map. The overload accepts only the schema string.
                int mapIndex = workbook.Worksheets.XmlMaps.Add(xmlSchema);
                XmlMap xmlMap = workbook.Worksheets.XmlMaps[mapIndex];
                xmlMap.Name = "DataMap";

                // Create a table (ListObject) covering the data range A1:B3
                // Parameters: firstRow, firstColumn, totalRows, totalColumns, hasHeaders
                int tableIndex = worksheet.ListObjects.Add(0, 0, 3, 2, true);
                ListObject table = worksheet.ListObjects[tableIndex];
                table.DisplayName = "ItemsTable";

                // Bind the table to the XML map using reflection (internal API)
                try
                {
                    MethodInfo setXmlMapMethod = typeof(ListObject).GetMethod("SetXmlMap",
                        BindingFlags.Instance | BindingFlags.NonPublic);
                    if (setXmlMapMethod != null)
                    {
                        setXmlMapMethod.Invoke(table, new object[] { xmlMap });
                    }
                    else
                    {
                        Console.WriteLine("Unable to bind the ListObject to the XmlMap via reflection.");
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Reflection error: {ex.Message}");
                }

                // Query which cell areas are linked to the <Name> element of each <Item>
                string xmlPath = "/Data/Item/Name";
                CellArea[] mappedAreas = worksheet.GetAreasOfXmlMapQuery(xmlPath, xmlMap);

                Console.WriteLine($"Mapping result for XML path '{xmlPath}':");
                if (mappedAreas.Length == 0)
                {
                    Console.WriteLine("  No cells are currently mapped to this XML path.");
                }
                else
                {
                    foreach (CellArea area in mappedAreas)
                    {
                        string startAddress = CellsHelper.CellIndexToName(area.StartRow, area.StartColumn);
                        string endAddress = CellsHelper.CellIndexToName(area.EndRow, area.EndColumn);
                        Console.WriteLine($"  Mapped cell area: {startAddress}:{endAddress}");

                        Cell firstCell = worksheet.Cells[area.StartRow, area.StartColumn];
                        Console.WriteLine($"    Value: {firstCell.StringValue}");
                    }
                }

                // Save the workbook
                string outputPath = "XmlMapRangeMappingDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}