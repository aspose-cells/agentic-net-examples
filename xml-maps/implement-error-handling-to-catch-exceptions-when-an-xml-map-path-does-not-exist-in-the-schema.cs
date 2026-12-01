// Title: Implement exception handling for missing XML map paths using Aspose.Cells in C#
// Common Searches: C# Aspose.Cells how to catch exception when GetAreasOfXmlMapQuery path is missing | Aspose.Cells query XML map with non‑existent XSD element and handle errors | How to add XML map from temporary XSD file and manage failures in Aspose.Cells | Aspose.Cells GetAreasOfXmlMapQuery returns empty result for invalid path in .NET | Best practice for error handling of XML map queries in Aspose.Cells C#
// Tags: Aspose.Cells XML map exception handling | GetAreasOfXmlMapQuery invalid path handling C# | temporary XSD file creation Aspose.Cells | query non‑existent XML element workbook Aspose | error handling for XmlMap queries .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace AsposeCellsXmlMapErrorHandling
{
    // The example creates a workbook, writes an XSD schema to a temporary file, adds the XML map, populates sample data, and then queries both a valid and a missing XML map path. Each operation is wrapped in try‑catch blocks to capture and report exceptions, demonstrating proper error handling for absent schema elements, and finally saves the workbook and cleans up the temporary XSD file.
    class Program
    {
        static void Main(string[] args)
        {
            // Initialize a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Sample XML schema (XSD) as a string.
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

            // Write the schema to a temporary file because Add(string) expects a file path.
            string tempXsdPath = Path.Combine(Path.GetTempPath(), "tempSchema.xsd");
            try
            {
                File.WriteAllText(tempXsdPath, xmlSchema);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to write temporary XSD file: {ex.Message}");
                return;
            }

            // Add the XML map to the workbook's collection.
            XmlMap xmlMap = null;
            try
            {
                if (File.Exists(tempXsdPath))
                {
                    int mapIndex = workbook.Worksheets.XmlMaps.Add(tempXsdPath);
                    xmlMap = workbook.Worksheets.XmlMaps[mapIndex];
                }
                else
                {
                    Console.WriteLine("Temporary XSD file not found.");
                    return;
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error adding XML map: {ex.Message}");
                return;
            }

            // Populate some data that matches the schema so we can test a valid query later.
            worksheet.Cells["A1"].PutValue("Name");
            worksheet.Cells["B1"].PutValue("Value");
            worksheet.Cells["A2"].PutValue("Item1");
            worksheet.Cells["B2"].PutValue(100);
            worksheet.Cells["A3"].PutValue("Item2");
            worksheet.Cells["B3"].PutValue(200);

            // -----------------------------------------------------------------
            // 1. Query an existing path – should succeed and return one or more CellArea objects.
            // -----------------------------------------------------------------
            string existingPath = "/Data/Item/Name";
            try
            {
                CellArea[] areas = worksheet.GetAreasOfXmlMapQuery(existingPath, xmlMap);
                Console.WriteLine($"Query for existing path \"{existingPath}\" returned {areas.Length} area(s).");
                foreach (CellArea area in areas)
                {
                    Console.WriteLine($"  Area: Row {area.StartRow}-{area.EndRow}, Column {area.StartColumn}-{area.EndColumn}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error querying existing path: {ex.Message}");
            }

            // -----------------------------------------------------------------
            // 2. Query a non‑existent path – we expect either an empty result or an exception.
            // -----------------------------------------------------------------
            string nonExistingPath = "/Data/Item/NonExistingElement";
            try
            {
                CellArea[] missingAreas = worksheet.GetAreasOfXmlMapQuery(nonExistingPath, xmlMap);

                if (missingAreas == null || missingAreas.Length == 0)
                {
                    Console.WriteLine($"No cells are mapped to the path \"{nonExistingPath}\" (path does not exist in the schema).");
                }
                else
                {
                    Console.WriteLine($"Unexpectedly found {missingAreas.Length} area(s) for non‑existent path \"{nonExistingPath}\".");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error querying non‑existent path \"{nonExistingPath}\": {ex.Message}");
            }

            // -----------------------------------------------------------------
            // Save the workbook to demonstrate that the program completed successfully.
            // -----------------------------------------------------------------
            string outputFile = "XmlMapErrorHandlingDemo.xlsx";
            try
            {
                workbook.Save(outputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputFile}\".");
            }
            catch (Exception saveEx)
            {
                Console.WriteLine($"Failed to save workbook: {saveEx.Message}");
            }

            // Clean up temporary XSD file
            try
            {
                if (File.Exists(tempXsdPath))
                {
                    File.Delete(tempXsdPath);
                }
            }
            catch
            {
                // Ignored – not critical if the file remains.
            }
        }
    }
}
