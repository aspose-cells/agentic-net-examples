// Title: Validate that a saved .xlsx workbook contains a specific custom XML part using Aspose.Cells for .NET
// Common Searches: how to confirm a custom XML part exists in a saved Excel file with Aspose.Cells C# | Aspose.Cells check customXml entry name in .xlsx archive after workbook.Save | C# inspect .xlsx zip for customXml/item1.xml using Aspose.Cells | verify custom XML part location in Excel package with Aspose.Cells .NET | read saved workbook as zip and validate customXml folder entries in C#
// Tags: Aspose.Cells verify custom XML part in XLSX | customXml folder entry check using ZipArchive C# | add custom XML part to workbook Aspose.Cells | validate custom XML part name after SaveFormat.Xlsx | inspect Excel package zip entries C#

using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Text;
using Aspose.Cells;

namespace ValidateCustomXmlPart
{
    // The example creates a Workbook, adds a custom XML part via the CustomXmlParts.Add method, saves the file as .xlsx, then opens the saved file as a ZipArchive to ensure the expected customXml entry (e.g., customXml/item1.xml) is present, reporting success or failure for each test case.
    class Program
    {
        static void Main(string[] args)
        {
            // Test data: output file name, XML content, expected zip entry name.
            var tests = new List<(string FileName, string XmlContent, string ExpectedEntry)>
            {
                ("Workbook1.xlsx",
                 @"<root><item id='1'>First</item></root>",
                 "customXml/item1.xml"),

                ("Workbook2.xlsx",
                 @"<data><record>Second</record></data>",
                 "customXml/item2.xml")
            };

            foreach (var (fileName, xmlContent, expectedEntry) in tests)
            {
                try
                {
                    // 1. Create a new workbook.
                    var workbook = new Workbook();

                    // 2. Add the XML content as a custom XML part.
                    // The Add method requires XML data as bytes and optional schema data.
                    // Passing null for schemaData adds the part without a schema.
                    int partIndex = workbook.CustomXmlParts.Add(Encoding.UTF8.GetBytes(xmlContent), null);

                    // 3. Save the workbook.
                    workbook.Save(fileName, SaveFormat.Xlsx);
                    Console.WriteLine($"Saved workbook: {fileName}");

                    // 4. Verify that the expected custom XML part exists inside the saved .xlsx package.
                    bool isValid = VerifyCustomXmlPart(fileName, expectedEntry);
                    Console.WriteLine(isValid
                        ? $"SUCCESS: Expected custom XML part '{expectedEntry}' found."
                        : $"FAILURE: Expected custom XML part '{expectedEntry}' NOT found.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"ERROR processing '{fileName}': {ex.Message}");
                }

                Console.WriteLine(new string('-', 60));
            }

            Console.WriteLine("Validation completed. Press any key to exit.");
            Console.ReadKey();
        }

        /// <param name="xlsxPath">Path to the saved workbook.</param>
        /// <param name="expectedEntryName">The zip entry name that should contain the custom XML part.</param>
        /// <returns>True if the entry exists; otherwise false.</returns>
        private static bool VerifyCustomXmlPart(string xlsxPath, string expectedEntryName)
        {
            if (!File.Exists(xlsxPath))
            {
                Console.WriteLine($"File not found: {xlsxPath}");
                return false;
            }

            try
            {
                using (ZipArchive archive = ZipFile.OpenRead(xlsxPath))
                {
                    // Custom XML parts are stored under the "customXml" folder.
                    ZipArchiveEntry entry = archive.GetEntry(expectedEntryName);
                    return entry != null;
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error inspecting zip archive: {ex.Message}");
                return false;
            }
        }
    }
}
