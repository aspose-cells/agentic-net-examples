// Title: Export an Excel worksheet to XML while preserving data types and formatting using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells export worksheet to XML with XSD schema and keep cell data types | How to retain Excel cell formatting when saving as XML using Aspose.Cells .NET | Export Excel data to XML using XmlMap API in Aspose.Cells C# example | Save workbook as SpreadsheetML to preserve styles with Aspose.Cells | Create XML map from XSD and export worksheet data in C# Aspose.Cells
// Tags: export worksheet to XML using XmlMap API | preserve cell data types in XML output | save workbook as SpreadsheetML to retain formatting | apply header and date styles in Aspose.Cells | use XSD schema to map Excel data to XML

using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;

namespace ExportWorksheetToXml
{
    // The example loads an existing workbook or creates a sample one with various data types, applies header and date styles, writes an XSD schema, adds an XML map, and exports the worksheet data to an XML file while preserving data types. It also demonstrates saving the workbook as SpreadsheetML (XML) to keep all cell formatting attributes.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output files
            string inputPath = "input.xlsx";
            string outputXmlPath = "exportedData.xml";
            string outputSpreadsheetMlPath = "exportedSpreadsheetML.xml";
            string schemaPath = "products.xsd";

            try
            {
                // -------------------------------------------------------------
                // 1. Load an existing workbook or create a new one with sample data
                // -------------------------------------------------------------
                Workbook workbook;
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from '{inputPath}'.");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine("Input file not found. Creating a sample workbook.");
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    sheet.Name = "SampleData";

                    // Populate cells with various data types
                    sheet.Cells["A1"].PutValue("Name");
                    sheet.Cells["B1"].PutValue("Quantity");
                    sheet.Cells["C1"].PutValue("Price");
                    sheet.Cells["D1"].PutValue("PurchaseDate");
                    sheet.Cells["E1"].PutValue("InStock");

                    sheet.Cells["A2"].PutValue("Apple");
                    sheet.Cells["B2"].PutValue(120);
                    sheet.Cells["C2"].PutValue(0.75);
                    sheet.Cells["D2"].PutValue(new DateTime(2023, 5, 12));
                    sheet.Cells["E2"].PutValue(true);

                    sheet.Cells["A3"].PutValue("Banana");
                    sheet.Cells["B3"].PutValue(85);
                    sheet.Cells["C3"].PutValue(0.55);
                    sheet.Cells["D3"].PutValue(new DateTime(2023, 5, 15));
                    sheet.Cells["E3"].PutValue(false);

                    // Apply header style
                    try
                    {
                        Style headerStyle = workbook.CreateStyle();
                        headerStyle.Font.IsBold = true;
                        headerStyle.ForegroundColor = Color.LightGray;
                        headerStyle.Pattern = BackgroundType.Solid;

                        StyleFlag headerFlag = new StyleFlag
                        {
                            Font = true,
                            CellShading = true
                        };

                        // Apply to the header range
                        sheet.Cells.CreateRange("A1:E1").ApplyStyle(headerStyle, headerFlag);
                    }
                    catch (Exception ex)
                    {
                        Console.Error.WriteLine("Error applying header style: " + ex.Message);
                    }

                    // Apply date style
                    try
                    {
                        Style dateStyle = workbook.CreateStyle();
                        dateStyle.Custom = "yyyy-mm-dd";

                        StyleFlag dateFlag = new StyleFlag
                        {
                            NumberFormat = true
                        };

                        sheet.Cells.CreateRange("D2:D3").ApplyStyle(dateStyle, dateFlag);
                    }
                    catch (Exception ex)
                    {
                        Console.Error.WriteLine("Error applying date style: " + ex.Message);
                    }
                }

                // -------------------------------------------------------------
                // 2. Define an XML schema that matches the worksheet layout
                // -------------------------------------------------------------
                string xmlSchema = @"
<xs:schema xmlns:xs='http://www.w3.org/2001/XMLSchema'>
  <xs:element name='Products'>
    <xs:complexType>
      <xs:sequence>
        <xs:element name='Product' maxOccurs='unbounded'>
          <xs:complexType>
            <xs:sequence>
              <xs:element name='Name' type='xs:string'/>
              <xs:element name='Quantity' type='xs:int'/>
              <xs:element name='Price' type='xs:decimal'/>
              <xs:element name='PurchaseDate' type='xs:date'/>
              <xs:element name='InStock' type='xs:boolean'/>
            </xs:sequence>
          </xs:complexType>
        </xs:element>
      </xs:sequence>
    </xs:complexType>
  </xs:element>
</xs:schema>";

                // -------------------------------------------------------------
                // 3. Write schema to a temporary file (if not already present)
                // -------------------------------------------------------------
                try
                {
                    if (!File.Exists(schemaPath))
                    {
                        File.WriteAllText(schemaPath, xmlSchema);
                    }
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine("Error writing XML schema file: " + ex.Message);
                    throw;
                }

                // -------------------------------------------------------------
                // 4. Add the XML map to the workbook (if not already present)
                // -------------------------------------------------------------
                int mapIndex = -1;
                for (int i = 0; i < workbook.Worksheets.XmlMaps.Count; i++)
                {
                    if (workbook.Worksheets.XmlMaps[i].Name == "ProductsMap")
                    {
                        mapIndex = i;
                        break;
                    }
                }

                if (mapIndex == -1)
                {
                    // Add the XML map using the schema file path
                    mapIndex = workbook.Worksheets.XmlMaps.Add(schemaPath);
                    workbook.Worksheets.XmlMaps[mapIndex].Name = "ProductsMap";
                }

                XmlMap xmlMap = workbook.Worksheets.XmlMaps[mapIndex];

                // -------------------------------------------------------------
                // 5. Export the worksheet data using the XML map
                // -------------------------------------------------------------
                try
                {
                    Console.WriteLine($"Exporting data to XML using map '{xmlMap.Name}'.");
                    workbook.ExportXml(xmlMap.Name, outputXmlPath);
                    Console.WriteLine($"Data exported successfully to '{outputXmlPath}'.");
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine("Error during XML export: " + ex.Message);
                }

                // -------------------------------------------------------------
                // 6. (Optional) Export the entire worksheet as SpreadsheetML
                //    This format preserves all cell formatting attributes.
                // -------------------------------------------------------------
                try
                {
                    Console.WriteLine($"Saving workbook as SpreadsheetML to '{outputSpreadsheetMlPath}'.");
                    workbook.Save(outputSpreadsheetMlPath, SaveFormat.Xml);
                    Console.WriteLine("SpreadsheetML file saved successfully.");
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine("Error saving SpreadsheetML: " + ex.Message);
                }

                Console.WriteLine("Operation completed.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An unexpected error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
                Environment.Exit(1);
            }
        }
    }
}
