using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using Aspose.Cells;

namespace ValidateCustomXmlParts
{
    class Program
    {
        // Helper method to create a workbook with a single XML map and save it.
        static void CreateWorkbookWithXmlMap(string filePath, string xmlSchema, out string expectedEntryName)
        {
            try
            {
                // Write the XML schema to a temporary file because XmlMaps.Add expects a file path.
                string tempSchemaPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString() + ".xsd");
                File.WriteAllText(tempSchemaPath, xmlSchema);

                // Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Add some sample data (optional, just to make the map useful).
                sheet.Cells["A1"].PutValue("ID");
                sheet.Cells["B1"].PutValue("Name");
                sheet.Cells["A2"].PutValue(1);
                sheet.Cells["B2"].PutValue("ItemOne");

                // Add the XML map to the workbook. The method returns the index of the map.
                int mapIndex = workbook.Worksheets.XmlMaps.Add(tempSchemaPath);
                XmlMap xmlMap = workbook.Worksheets.XmlMaps[mapIndex];

                // Give the map a friendly name (helps when inspecting the file manually).
                xmlMap.Name = $"Map_{Path.GetFileNameWithoutExtension(filePath)}";

                // Save the workbook as XLSX (which is a ZIP package).
                workbook.Save(filePath, SaveFormat.Xlsx);

                // Predict the custom XML part entry name.
                expectedEntryName = $"customXml/item{mapIndex + 1}.xml";

                // Clean up the temporary schema file.
                File.Delete(tempSchemaPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error creating workbook '{filePath}': {ex.Message}");
                expectedEntryName = string.Empty;
                throw;
            }
        }

        // Helper method to verify that a given ZIP entry exists inside the saved workbook.
        static bool VerifyCustomXmlPart(string workbookPath, string expectedEntryName)
        {
            if (!File.Exists(workbookPath))
                throw new FileNotFoundException($"Workbook file not found: {workbookPath}");

            // Open the XLSX file as a ZIP archive.
            using (FileStream fs = new FileStream(workbookPath, FileMode.Open, FileAccess.Read))
            using (ZipArchive zip = new ZipArchive(fs, ZipArchiveMode.Read))
            {
                // Look for the expected entry.
                ZipArchiveEntry entry = zip.GetEntry(expectedEntryName);
                return entry != null;
            }
        }

        static void Main(string[] args)
        {
            // Ensure the Aspose.Cells license is set if you have one.
            // License license = new License();
            // license.SetLicense("Aspose.Cells.lic");

            // Define a simple XML schema that will be used for the custom XML part.
            string xmlSchema = @"
                <xs:schema xmlns:xs='http://www.w3.org/2001/XMLSchema'>
                  <xs:element name='Root'>
                    <xs:complexType>
                      <xs:sequence>
                        <xs:element name='Item' maxOccurs='unbounded'>
                          <xs:complexType>
                            <xs:sequence>
                              <xs:element name='ID' type='xs:int'/>
                              <xs:element name='Name' type='xs:string'/>
                            </xs:sequence>
                          </xs:complexType>
                        </xs:element>
                      </xs:sequence>
                    </xs:complexType>
                  </xs:element>
                </xs:schema>";

            // Prepare a list of workbooks we will generate and validate.
            var workbooks = new List<(string Path, string ExpectedEntry)>();

            // Create first workbook.
            string wb1Path = "Workbook1.xlsx";
            CreateWorkbookWithXmlMap(wb1Path, xmlSchema, out string expectedEntry1);
            workbooks.Add((wb1Path, expectedEntry1));

            // Create second workbook (different file name, same schema – will get a second item index).
            string wb2Path = "Workbook2.xlsx";
            CreateWorkbookWithXmlMap(wb2Path, xmlSchema, out string expectedEntry2);
            workbooks.Add((wb2Path, expectedEntry2));

            // Validate each workbook.
            Console.WriteLine("Custom XML Part Validation Results:");
            foreach (var (Path, ExpectedEntry) in workbooks)
            {
                bool exists = false;
                try
                {
                    exists = VerifyCustomXmlPart(Path, ExpectedEntry);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error processing '{Path}': {ex.Message}");
                    continue;
                }

                if (exists)
                {
                    Console.WriteLine($"[PASS] '{Path}' contains expected custom XML part '{ExpectedEntry}'.");
                }
                else
                {
                    Console.WriteLine($"[FAIL] '{Path}' does NOT contain expected custom XML part '{ExpectedEntry}'.");
                }
            }

            // Keep console window open when run from IDE.
            Console.WriteLine("Validation complete. Press any key to exit.");
            Console.ReadKey();
        }
    }
}