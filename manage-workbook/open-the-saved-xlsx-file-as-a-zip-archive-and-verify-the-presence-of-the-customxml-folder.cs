// Title: Verify the presence of the customXml folder in an .xlsx workbook by opening it as a ZIP archive with C# and Aspose.Cells
// Common Searches: how to check if an Excel .xlsx file contains a customXml folder using C# | C# open .xlsx as zip and list customXml entries with Aspose.Cells | validate custom XML parts in a workbook saved by Aspose.Cells | using System.IO.Compression to verify customXml directory in an Excel package | detect missing customXml folder in generated .xlsx file C#
// Tags: C# ZipArchive read XLSX package | Aspose.Cells XML map creation | verify customXml directory in Excel file | detect custom XML parts in workbook | validate Excel package structure .NET

using System;
using System.IO;
using System.IO.Compression;
using System.Linq;
using Aspose.Cells;

// The sample determines the target .xlsx path, creates a minimal workbook with an XML map if the file is absent, saves it, then opens the workbook as a ZipArchive, scans for entries under the "customXml/" directory, and reports whether the customXml folder exists, handling ZIP and general errors.
class Program
{
    static void Main(string[] args)
    {
        // Determine the Excel file path (command‑line argument or default).
        string excelPath = args.Length > 0 ? args[0] : "sample.xlsx";

        // If the file does not exist, create a minimal workbook that includes a custom XML map.
        if (!File.Exists(excelPath))
        {
            Console.WriteLine($"File \"{excelPath}\" not found. Creating a workbook with a custom XML map...");

            try
            {
                // Simple XML schema defining a root element <Data> with repeating <Item>.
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

                // Create a new workbook and add the XML map.
                Workbook wb = new Workbook();
                int mapIndex = wb.Worksheets.XmlMaps.Add(xmlSchema);
                XmlMap xmlMap = wb.Worksheets.XmlMaps[mapIndex];

                // Populate some data that matches the schema.
                Worksheet ws = wb.Worksheets[0];
                ws.Cells["A1"].PutValue("Name");
                ws.Cells["B1"].PutValue("Value");
                ws.Cells["A2"].PutValue("Item1");
                ws.Cells["B2"].PutValue(100);
                ws.Cells["A3"].PutValue("Item2");
                ws.Cells["B3"].PutValue(200);

                // NOTE: ImportXmlMap is not required for the verification task and may not be
                // available in all Aspose.Cells versions, so it is omitted.

                // Save the workbook.
                wb.Save(excelPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved as \"{excelPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error while creating the workbook:");
                Console.WriteLine(ex.Message);
                return;
            }
        }

        // Verify that the "customXml" folder exists inside the .xlsx package.
        try
        {
            using (FileStream fs = new FileStream(excelPath, FileMode.Open, FileAccess.Read))
            using (ZipArchive archive = new ZipArchive(fs, ZipArchiveMode.Read, leaveOpen: false))
            {
                bool hasCustomXmlFolder = archive.Entries.Any(e =>
                    e.FullName.Equals("customXml/", StringComparison.OrdinalIgnoreCase) ||
                    e.FullName.StartsWith("customXml/", StringComparison.OrdinalIgnoreCase));

                if (hasCustomXmlFolder)
                {
                    Console.WriteLine($"Verification succeeded: The \"customXml\" folder exists in \"{excelPath}\".");
                }
                else
                {
                    Console.WriteLine($"Verification failed: The \"customXml\" folder was NOT found in \"{excelPath}\".");
                }
            }
        }
        catch (InvalidDataException ide)
        {
            Console.WriteLine($"Error: The file \"{excelPath}\" is not a valid ZIP archive or is corrupted.");
            Console.WriteLine(ide.Message);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An unexpected error occurred while processing \"{excelPath}\":");
            Console.WriteLine(ex.Message);
        }
    }
}
