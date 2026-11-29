// Title: Add multiple custom XML parts to an Excel workbook and verify their presence in the customXml folder with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells add multiple custom XML parts to an XLSX workbook | How to check customXml folder contents after saving a workbook with Aspose.Cells | Set custom XML part ID and verify its presence in the zip package using Aspose.Cells .NET | Enumerate customXml entries in an Excel file created by Aspose.Cells | Validate that custom XML sections are stored as customXml/{ID}.xml in a saved workbook
// Tags: add custom xml parts Aspose.Cells C# | customXml folder verification Aspose.Cells | custom xml part ID assignment .NET | inspect xlsx zip archive C# | multiple custom xml sections workbook

using System;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Markup;

namespace CustomXmlPartsDemo
{
    // The example creates a new workbook, adds three custom XML parts with distinct IDs, saves the file as XLSX, opens the package as a zip archive, lists entries under the customXml folder, and confirms each part is stored as customXml/{ID}.xml.
    class Program
    {
        static void Main()
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Add some sample data (optional)
                Worksheet ws = workbook.Worksheets[0];
                ws.Cells["A1"].PutValue("Sample");
                ws.Cells["B1"].PutValue(123);

                // Define XML strings for different sections
                string xmlSection1 = @"<Section1><Item>Value1</Item></Section1>";
                string xmlSection2 = @"<Section2><Item>Value2</Item></Section2>";
                string xmlSection3 = @"<Section3><Item>Value3</Item></Section3>";

                // Add custom XML parts to the workbook (schemaData is optional, pass null)
                int index1 = workbook.CustomXmlParts.Add(Encoding.UTF8.GetBytes(xmlSection1), null);
                CustomXmlPart part1 = workbook.CustomXmlParts[index1];
                part1.ID = "section1";

                int index2 = workbook.CustomXmlParts.Add(Encoding.UTF8.GetBytes(xmlSection2), null);
                CustomXmlPart part2 = workbook.CustomXmlParts[index2];
                part2.ID = "section2";

                int index3 = workbook.CustomXmlParts.Add(Encoding.UTF8.GetBytes(xmlSection3), null);
                CustomXmlPart part3 = workbook.CustomXmlParts[index3];
                part3.ID = "section3";

                // Save workbook to a memory stream in XLSX format
                using (MemoryStream ms = new MemoryStream())
                {
                    workbook.Save(ms, SaveFormat.Xlsx);
                    ms.Position = 0;

                    // Open the XLSX package as a zip archive
                    using (ZipArchive zip = new ZipArchive(ms, ZipArchiveMode.Read, true))
                    {
                        // Locate all entries under the customXml folder
                        var customXmlEntries = zip.Entries
                            .Where(e => e.FullName.StartsWith("customXml/", StringComparison.OrdinalIgnoreCase)
                                        && e.FullName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase))
                            .ToList();

                        Console.WriteLine($"Custom XML parts found in the package: {customXmlEntries.Count}");
                        foreach (var entry in customXmlEntries)
                        {
                            Console.WriteLine($" - {entry.FullName}");
                        }

                        // Verify that each added part is present
                        bool allPresent = true;
                        foreach (var part in new[] { part1, part2, part3 })
                        {
                            // Expected entry name is customXml/{ID}.xml
                            string expectedName = $"customXml/{part.ID}.xml";
                            bool exists = customXmlEntries.Any(e => e.FullName.Equals(expectedName, StringComparison.OrdinalIgnoreCase));
                            Console.WriteLine($"Verification for part ID '{part.ID}': {(exists ? "Found" : "Missing")}");
                            if (!exists) allPresent = false;
                        }

                        Console.WriteLine(allPresent
                            ? "All custom XML parts are correctly stored."
                            : "One or more custom XML parts are missing.");
                    }

                    // Save the workbook to disk for manual inspection (optional)
                    string outPath = "CustomXmlDemo.xlsx";
                    try
                    {
                        File.WriteAllBytes(outPath, ms.ToArray());
                        Console.WriteLine($"Workbook saved to '{outPath}'.");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Failed to save workbook: {ex.Message}");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
