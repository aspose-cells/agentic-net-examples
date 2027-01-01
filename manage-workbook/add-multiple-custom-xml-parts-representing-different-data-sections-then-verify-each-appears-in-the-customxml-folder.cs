// Title: Create multiple custom XML parts in an Excel workbook and confirm their entries in the customXml folder using Aspose.Cells for .NET (C#)
// Common Searches: how to insert several custom XML parts into an Excel file with Aspose.Cells C# | verify that customXml parts are saved in the .xlsx package using Aspose.Cells | Aspose.Cells C# add custom XML part without schema and check zip entry | list custom XML part IDs and locate them in the customXml folder after saving workbook | read customXml folder contents from a saved workbook using ZipArchive in C#
// Tags: add multiple custom XML parts Aspose.Cells | customXml folder entry verification .xlsx | custom XML part ID retrieval Aspose.Cells | save workbook with custom XML parts C# | inspect Excel package zip archive Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Markup;

namespace AsposeCellsCustomXmlDemo
{
    // The example creates a new Workbook, adds three distinct XML strings as custom XML parts (without schemas), saves the file as an .xlsx, and then opens the saved package with ZipArchive to verify that each part appears as an entry under the customXml folder using the generated part IDs.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path for the output workbook
                string outputPath = "CustomXmlDemo.xlsx";

                // Create a new workbook
                Workbook workbook = new Workbook();

                // (Optional) Add some data to the first worksheet
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Cells["A1"].PutValue("Sample");
                sheet.Cells["B1"].PutValue(123);

                // Prepare XML strings representing different data sections
                string xmlSection1 = @"<Section1><Item>Value1</Item></Section1>";
                string xmlSection2 = @"<Section2><Item>Value2</Item></Section2>";
                string xmlSection3 = @"<Section3><Item>Value3</Item></Section3>";

                // Add the XML strings as custom XML parts (data as byte[], no schema)
                int idx1 = workbook.CustomXmlParts.Add(Encoding.UTF8.GetBytes(xmlSection1), null);
                CustomXmlPart part1 = workbook.CustomXmlParts[idx1];

                int idx2 = workbook.CustomXmlParts.Add(Encoding.UTF8.GetBytes(xmlSection2), null);
                CustomXmlPart part2 = workbook.CustomXmlParts[idx2];

                int idx3 = workbook.CustomXmlParts.Add(Encoding.UTF8.GetBytes(xmlSection3), null);
                CustomXmlPart part3 = workbook.CustomXmlParts[idx3];

                // Keep track of the expected entry names inside the .xlsx package
                List<string> expectedEntries = new List<string>
                {
                    $"customXml/{part1.ID}.xml",
                    $"customXml/{part2.ID}.xml",
                    $"customXml/{part3.ID}.xml"
                };

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");

                // Verify that each custom XML part appears in the customXml folder of the package
                Console.WriteLine("\nVerifying custom XML parts inside the package:");
                using (ZipArchive zip = ZipFile.OpenRead(outputPath))
                {
                    foreach (string entryPath in expectedEntries)
                    {
                        ZipArchiveEntry entry = zip.GetEntry(entryPath);
                        bool exists = entry != null;
                        Console.WriteLine($"{entryPath} : {(exists ? "Found" : "Missing")}");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
