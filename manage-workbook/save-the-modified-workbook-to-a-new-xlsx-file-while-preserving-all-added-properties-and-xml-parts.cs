// Title: How to save an Aspose.Cells workbook as a new .xlsx file while preserving custom document properties, content‑type properties, and XML maps in C#
// Common Searches: C# Aspose.Cells save workbook with custom document properties and XML map | preserve content type properties when saving Excel file using Aspose.Cells .NET | add and retain XML map in Excel workbook with Aspose.Cells before saving | how to keep built‑in and custom properties after modifying workbook in Aspose.Cells | save modified workbook to new XLSX while keeping added XML parts Aspose.Cells
// Tags: save workbook with custom document properties Aspose.Cells | preserve XML map in XLSX using Aspose.Cells | add content type property to Excel package Aspose.Cells | retain built‑in document properties when saving Aspose.Cells workbook | Aspose.Cells SaveFormat Xlsx with added XML parts

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Properties;

namespace AsposeCellsSaveWithProperties
{
    // The example loads an existing XLSX file (or creates a sample one), adds a content‑type property, a custom document property, updates a built‑in property, inserts an XML map based on a schema, populates matching data, creates a ListObject table, and then saves the workbook to a new .xlsx file using Aspose.Cells, ensuring all added properties and XML parts are retained.
    class Program
    {
        static void Main(string[] args)
        {
            // Define file paths
            string inputPath = "input.xlsx";
            string outputPath = "output_modified.xlsx";

            // Ensure the input workbook exists; if not, create a simple one.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook.");
                CreateSampleWorkbook(inputPath);
            }

            try
            {
                // Load the existing workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook \"{inputPath}\" successfully.");

                // -------------------------------------------------
                // 1. Add Content Type Property (preserved in the package)
                // -------------------------------------------------
                int ctIndex = workbook.ContentTypeProperties.Add("Project", "AsposeDemo", "text");
                ContentTypeProperty ctProp = workbook.ContentTypeProperties[ctIndex];
                ctProp.IsNillable = true;
                Console.WriteLine($"Added ContentTypeProperty: Name={ctProp.Name}, Value={ctProp.Value}, Type={ctProp.Type}, IsNillable={ctProp.IsNillable}");

                // -------------------------------------------------
                // 2. Add Custom Document Property
                // -------------------------------------------------
                workbook.CustomDocumentProperties.Add("ReviewedBy", "John Doe");
                Console.WriteLine("Added CustomDocumentProperty: ReviewedBy = John Doe");

                // -------------------------------------------------
                // 3. Modify Built‑in Document Property
                // -------------------------------------------------
                workbook.BuiltInDocumentProperties.Title = "Demo Workbook with Properties and XML Map";
                Console.WriteLine($"Set BuiltInDocumentProperty Title to \"{workbook.BuiltInDocumentProperties.Title}\"");

                // -------------------------------------------------
                // 4. Add an XML Map (XML part) to the workbook
                // -------------------------------------------------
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

                // Add the XML map to the workbook's XmlMaps collection.
                int mapIndex = workbook.Worksheets.XmlMaps.Add(xmlSchema);
                XmlMap xmlMap = workbook.Worksheets.XmlMaps[mapIndex];
                Console.WriteLine($"Added XmlMap with name \"{xmlMap.Name}\" and root element \"{xmlMap.RootElementName}\".");

                // Populate sample data that matches the schema.
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Cells["A1"].PutValue("Name");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["A2"].PutValue("Item1");
                sheet.Cells["B2"].PutValue(100);
                sheet.Cells["A3"].PutValue("Item2");
                sheet.Cells["B3"].PutValue(200);

                // Create a ListObject (table) that contains the sample data.
                int listObjectIndex = sheet.ListObjects.Add(0, 0, 2, 1, true);
                var listObject = sheet.ListObjects[listObjectIndex];
                Console.WriteLine("Created ListObject to hold sample data.");

                // -------------------------------------------------
                // 5. Save the modified workbook preserving all added parts
                // -------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\" with all properties and XML parts preserved.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="path">The file path where the workbook will be saved.</param>
        private static void CreateSampleWorkbook(string path)
        {
            try
            {
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];
                ws.Name = "Sheet1";
                ws.Cells["A1"].PutValue("Sample");
                ws.Cells["B1"].PutValue(123);
                wb.Save(path, SaveFormat.Xlsx);
                Console.WriteLine($"Sample workbook created at \"{path}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Failed to create sample workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
