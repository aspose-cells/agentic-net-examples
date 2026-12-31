using System;
using System.Collections.Generic;
using System.IO;
using System.Xml;
using Aspose.Cells;

namespace XmlMapCellCommentDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            const string outputFile = "XmlMappedComments.xlsx";

            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and add sample data
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                cells["A1"].PutValue("Name");
                cells["B1"].PutValue("Value");
                cells["A2"].PutValue("Item1");
                cells["B2"].PutValue(100);
                cells["A3"].PutValue("Item2");
                cells["B3"].PutValue(200);

                // -----------------------------------------------------------------
                // 2. Define an XML schema (XSD) that matches the sample data
                // -----------------------------------------------------------------
                string xmlSchema = @"
<xs:schema xmlns:xs='http://www.w3.org/2001/XMLSchema'>
  <xs:element name='Root'>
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

                // Save schema to a temporary file to satisfy XmlMaps.Add(string url)
                string schemaPath = Path.Combine(Path.GetTempPath(), "tempSchema.xsd");
                File.WriteAllText(schemaPath, xmlSchema);

                // -----------------------------------------------------------------
                // 3. Add the XML map to the workbook
                // -----------------------------------------------------------------
                int mapIndex = workbook.Worksheets.XmlMaps.Add(schemaPath);
                XmlMap xmlMap = workbook.Worksheets.XmlMaps[mapIndex];

                // -----------------------------------------------------------------
                // 4. Import a sample XML document so that the map becomes linked
                // -----------------------------------------------------------------
                string sampleXml = @"
<Root>
  <Item>
    <Name>Item1</Name>
    <Value>100</Value>
  </Item>
  <Item>
    <Name>Item2</Name>
    <Value>200</Value>
  </Item>
</Root>";

                // Save sample XML to a temporary file for ImportXml
                string xmlPath = Path.Combine(Path.GetTempPath(), "tempData.xml");
                File.WriteAllText(xmlPath, sampleXml);

                // Import the XML data starting at cell A1
                workbook.ImportXml(xmlPath, sheet.Name, 0, 0);

                // -----------------------------------------------------------------
                // 5. Parse the XML schema to obtain every element's XPath.
                // -----------------------------------------------------------------
                XmlDocument schemaDoc = new XmlDocument();
                schemaDoc.LoadXml(xmlSchema);
                List<string> xpaths = new List<string>();
                BuildElementXPaths(schemaDoc.DocumentElement, "", xpaths);

                // -----------------------------------------------------------------
                // 6. Add a comment with the XPath to each mapped cell.
                // -----------------------------------------------------------------
                foreach (string xpath in xpaths)
                {
                    CellArea[] areas = sheet.GetAreasOfXmlMapQuery(xpath, xmlMap);
                    foreach (CellArea area in areas)
                    {
                        for (int row = area.StartRow; row <= area.EndRow; row++)
                        {
                            for (int col = area.StartColumn; col <= area.EndColumn; col++)
                            {
                                string cellName = CellsHelper.CellIndexToName(row, col);
                                int commentIdx = sheet.Comments.Add(cellName);
                                Comment comment = sheet.Comments[commentIdx];
                                comment.Note = $"XPath: {xpath}";
                            }
                        }
                    }
                }

                // -----------------------------------------------------------------
                // 7. Save the workbook
                // -----------------------------------------------------------------
                workbook.Save(outputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputFile}'. Each XML‑mapped cell now has a comment with its XPath.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }

        /// <summary>
        /// Recursively builds XPath strings for all element nodes in an XSD.
        /// </summary>
        /// <param name="node">Current XML node.</param>
        /// <param name="currentPath">XPath accumulated so far.</param>
        /// <param name="paths">Collection to store the resulting XPaths.</param>
        private static void BuildElementXPaths(XmlNode node, string currentPath, List<string> paths)
        {
            if (node == null) return;

            if (node.LocalName == "element")
            {
                string name = node.Attributes["name"]?.Value;
                if (!string.IsNullOrEmpty(name))
                {
                    string newPath = $"{currentPath}/{name}";
                    paths.Add(newPath);

                    foreach (XmlNode child in node.ChildNodes)
                    {
                        BuildElementXPaths(child, newPath, paths);
                    }
                }
            }
            else
            {
                foreach (XmlNode child in node.ChildNodes)
                {
                    BuildElementXPaths(child, currentPath, paths);
                }
            }
        }
    }
}