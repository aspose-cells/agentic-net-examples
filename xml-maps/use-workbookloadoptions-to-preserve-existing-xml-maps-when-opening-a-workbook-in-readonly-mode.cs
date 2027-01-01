using System;
using System.IO;
using Aspose.Cells;

namespace PreserveXmlMapsDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the temporary workbook that will contain an XML map.
            string originalPath = "original.xlsx";

            // -----------------------------------------------------------------
            // Step 1: Create a workbook, add an XML map and save it.
            // -----------------------------------------------------------------
            try
            {
                CreateWorkbookWithXmlMap(originalPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create workbook: {ex.Message}");
                return;
            }

            // Ensure the workbook file exists before attempting to load it.
            if (!File.Exists(originalPath))
            {
                Console.WriteLine($"Error: The file \"{originalPath}\" was not found.");
                return;
            }

            // -----------------------------------------------------------------
            // Step 2: Load the workbook while preserving XML maps.
            // -----------------------------------------------------------------
            LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx);
            // The PreserveXmlMap option is enabled by default for XLSX files,
            // so no explicit property is required.

            Workbook readOnlyWorkbook = null;
            try
            {
                readOnlyWorkbook = new Workbook(originalPath, loadOptions);
                Console.WriteLine("Workbook loaded successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // Step 3: Verify that the XML map is still present.
            // -----------------------------------------------------------------
            if (readOnlyWorkbook.Worksheets.XmlMaps.Count > 0)
            {
                Console.WriteLine($"XML maps preserved: {readOnlyWorkbook.Worksheets.XmlMaps.Count} map(s) found.");
                for (int i = 0; i < readOnlyWorkbook.Worksheets.XmlMaps.Count; i++)
                {
                    XmlMap map = readOnlyWorkbook.Worksheets.XmlMaps[i];
                    Console.WriteLine($"  Map {i + 1}: Name = \"{map.Name}\", RootElement = \"{map.RootElementName}\"");
                }

                // Optional: Export the XML using the preserved map to demonstrate it works.
                string exportPath = "exported.xml";
                try
                {
                    // Use the first map's name for export.
                    string mapName = readOnlyWorkbook.Worksheets.XmlMaps[0].Name;
                    readOnlyWorkbook.ExportXml(mapName, exportPath);
                    Console.WriteLine($"XML exported successfully to \"{exportPath}\" using map \"{mapName}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to export XML: {ex.Message}");
                }
            }
            else
            {
                Console.WriteLine("No XML maps were found after loading. PreserveXmlMap may not have been applied correctly.");
            }

            // -----------------------------------------------------------------
            // Cleanup: Dispose the workbook.
            // -----------------------------------------------------------------
            readOnlyWorkbook?.Dispose();
        }

        /// <summary>
        /// Creates a simple workbook, adds a sample XML schema as an XML map,
        /// populates some data, and saves it to the specified file.
        /// </summary>
        /// <param name="filePath">The full path where the workbook will be saved.</param>
        private static void CreateWorkbookWithXmlMap(string filePath)
        {
            // Create a new workbook.
            Workbook wb = new Workbook();

            // Access the first worksheet.
            Worksheet ws = wb.Worksheets[0];

            // Populate some sample data.
            ws.Cells["A1"].PutValue("Name");
            ws.Cells["B1"].PutValue("Value");
            ws.Cells["A2"].PutValue("Item1");
            ws.Cells["B2"].PutValue(100);
            ws.Cells["A3"].PutValue("Item2");
            ws.Cells["B3"].PutValue(200);

            // Define a simple XML schema that matches the data layout.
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

            // Add the XML map to the workbook.
            int mapIndex = wb.Worksheets.XmlMaps.Add(xmlSchema);
            XmlMap xmlMap = wb.Worksheets.XmlMaps[mapIndex];
            xmlMap.Name = "SampleMap";

            // Save the workbook to the provided path.
            try
            {
                wb.Save(filePath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook with XML map saved to \"{filePath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
                throw;
            }
            finally
            {
                wb.Dispose();
            }
        }
    }
}