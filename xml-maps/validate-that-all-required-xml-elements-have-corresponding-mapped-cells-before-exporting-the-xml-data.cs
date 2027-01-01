using System;
using System.Collections.Generic;
using System.IO;
using System.Xml;
using System.Xml.Schema;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace XmlMapValidationDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Prepare sample XSD (if not already present)
                // -----------------------------------------------------------------
                const string xsdFile = "sample.xsd";
                if (!File.Exists(xsdFile))
                {
                    string xsdContent = @"<?xml version='1.0' encoding='utf-8'?>
<xs:schema xmlns:xs='http://www.w3.org/2001/XMLSchema'>
  <xs:element name='Data'>
    <xs:complexType>
      <xs:sequence>
        <xs:element name='Item' maxOccurs='unbounded'>
          <xs:complexType>
            <xs:sequence>
              <xs:element name='Name' type='xs:string' />
              <xs:element name='Value' type='xs:integer' />
            </xs:sequence>
          </xs:complexType>
        </xs:element>
      </xs:sequence>
    </xs:complexType>
  </xs:element>
</xs:schema>";
                    File.WriteAllText(xsdFile, xsdContent);
                    Console.WriteLine($"Created sample XSD file: {xsdFile}");
                }

                // -----------------------------------------------------------------
                // 2. Load the XSD and extract required element XPath strings
                // -----------------------------------------------------------------
                List<string> requiredPaths = GetRequiredElementPathsFromXsd(xsdFile);
                Console.WriteLine("Required XML element paths extracted from XSD:");
                foreach (var p in requiredPaths)
                    Console.WriteLine($"  {p}");

                // -----------------------------------------------------------------
                // 3. Create a workbook and add the XmlMap based on the XSD
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                int mapIndex = workbook.Worksheets.XmlMaps.Add(xsdFile);
                XmlMap xmlMap = workbook.Worksheets.XmlMaps[mapIndex];
                Console.WriteLine($"XmlMap added with name: {xmlMap.Name}");

                // -----------------------------------------------------------------
                // 4. Manually map cells to the XML elements (demo purpose)
                // -----------------------------------------------------------------
                worksheet.Cells["A1"].PutValue("Name");
                worksheet.Cells["B1"].PutValue("Value");
                worksheet.Cells["A2"].PutValue("Item1");
                worksheet.Cells["B2"].PutValue(100);
                worksheet.Cells["A3"].PutValue("Item2");
                worksheet.Cells["B3"].PutValue(200);

                // Create a ListObject (table). Binding to XmlMap is not required for validation.
                ListObjectCollection tables = worksheet.ListObjects;
                int tableIdx = tables.Add(0, 0, 2, 1, true); // rows 0‑2, cols 0‑1
                ListObject table = tables[tableIdx];
                table.ShowHeaderRow = true;
                table.ShowTotals = false;
                Console.WriteLine("Created ListObject.");

                // -----------------------------------------------------------------
                // 5. Validate that every required XML element has at least one mapped cell
                // -----------------------------------------------------------------
                bool allMapped = true;
                foreach (string path in requiredPaths)
                {
                    // Use the modern API to retrieve mapped areas.
                    CellArea[] areas = worksheet.GetAreasOfXmlMapQuery(path, xmlMap);
                    if (areas == null || areas.Length == 0)
                    {
                        Console.WriteLine($"ERROR: No cell mapping found for required XML element path '{path}'.");
                        allMapped = false;
                    }
                    else
                    {
                        Console.WriteLine($"Mapped '{path}' to {areas.Length} cell area(s).");
                    }
                }

                if (!allMapped)
                {
                    Console.WriteLine("Validation failed – not all required XML elements are mapped. Export aborted.");
                    return;
                }

                // -----------------------------------------------------------------
                // 6. Export the workbook data to XML using the validated XmlMap
                // -----------------------------------------------------------------
                const string outputXml = "ExportedData.xml";
                try
                {
                    workbook.ExportXml(xmlMap.Name, outputXml);
                    Console.WriteLine($"XML exported successfully to '{outputXml}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"ERROR: Failed to export XML. {ex.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unhandled exception: {ex.Message}");
            }
        }

        /// <summary>
        /// Loads an XSD file and returns a list of XPath strings for all elements
        /// that are required (minOccurs &gt; 0). The returned paths are absolute
        /// starting from the root element (e.g. "/Data/Item/Name").
        /// </summary>
        private static List<string> GetRequiredElementPathsFromXsd(string xsdPath)
        {
            var requiredPaths = new List<string>();
            XmlSchemaSet schemaSet = new XmlSchemaSet();

            using (FileStream fs = new FileStream(xsdPath, FileMode.Open, FileAccess.Read))
            {
                XmlSchema schema = XmlSchema.Read(fs, (sender, e) =>
                {
                    Console.WriteLine($"XSD Read Warning/Error: {e.Message}");
                });
                if (schema != null)
                {
                    schemaSet.Add(schema);
                }
            }

            schemaSet.Compile();

            foreach (XmlSchema schema in schemaSet.Schemas())
            {
                foreach (XmlSchemaObject item in schema.Items)
                {
                    if (item is XmlSchemaElement rootElement)
                    {
                        string rootPath = "/" + rootElement.Name;
                        ProcessSchemaElement(rootElement, rootPath, requiredPaths);
                    }
                }
            }

            return requiredPaths;
        }

        /// <summary>
        /// Recursively walks through an XmlSchemaElement and collects paths of elements
        /// that have minOccurs &gt; 0 (i.e., required). Complex types are traversed further.
        /// </summary>
        private static void ProcessSchemaElement(XmlSchemaElement element, string currentPath, List<string> paths)
        {
            // Determine if the element is required
            bool isRequired = (element.MinOccurs > 0);
            if (isRequired)
            {
                // Add the path for required elements (including complex ones)
                paths.Add(currentPath);
            }

            // If the element has a complex type, explore its child elements.
            if (element.ElementSchemaType is XmlSchemaComplexType complexType && complexType.Particle != null)
            {
                switch (complexType.Particle)
                {
                    case XmlSchemaSequence sequence:
                        foreach (XmlSchemaObject child in sequence.Items)
                        {
                            if (child is XmlSchemaElement childElement)
                            {
                                string childPath = $"{currentPath}/{childElement.Name}";
                                ProcessSchemaElement(childElement, childPath, paths);
                            }
                        }
                        break;

                    case XmlSchemaChoice choice:
                        foreach (XmlSchemaObject child in choice.Items)
                        {
                            if (child is XmlSchemaElement childElement)
                            {
                                string childPath = $"{currentPath}/{childElement.Name}";
                                ProcessSchemaElement(childElement, childPath, paths);
                            }
                        }
                        break;

                    case XmlSchemaAll all:
                        foreach (XmlSchemaObject child in all.Items)
                        {
                            if (child is XmlSchemaElement childElement)
                            {
                                string childPath = $"{currentPath}/{childElement.Name}";
                                ProcessSchemaElement(childElement, childPath, paths);
                            }
                        }
                        break;
                }
            }
        }
    }
}