// Title: Generate an XML file listing all named ranges and tables in an Excel workbook using Aspose.Cells for .NET
// Common Searches: how to list named ranges and tables from an Excel file with Aspose.Cells C# | export Excel named ranges to XML using Aspose.Cells .NET | C# Aspose.Cells GetNamedRangesAndTables example for XML output | create XML representation of workbook named ranges with Aspose.Cells | Aspose.Cells write named range references to XML file in C# | sample code to generate XML of Excel named ranges and tables using Aspose.Cells
// Tags: Aspose.Cells GetNamedRangesAndTables XML export | C# serialize Excel named ranges to XML | XmlWriter usage with Aspose.Cells named ranges | extract workbook tables and named ranges Aspose.Cells | generate XML list of Excel named ranges C#

using System;
using System.IO;
using System.Xml;
using Aspose.Cells;

namespace NamedRangesXmlExport
{
    // The example loads (or creates) an Excel workbook, retrieves all named ranges and tables via GetNamedRangesAndTables(), builds sheet!address references, and writes them to a UTF‑8 indented XML file (named_ranges.xml) using XmlWriter.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Determine the workbook to process
                Workbook workbook;
                string inputPath = args.Length > 0 ? args[0] : string.Empty;

                if (!string.IsNullOrEmpty(inputPath) && File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine("No valid input file supplied. Creating a sample workbook with named ranges.");
                    workbook = CreateSampleWorkbook();
                }

                // Retrieve all named ranges and tables
                Aspose.Cells.Range[] namedRanges = workbook.Worksheets.GetNamedRangesAndTables();

                if (namedRanges == null || namedRanges.Length == 0)
                {
                    Console.WriteLine("No named ranges or tables were found in the workbook.");
                    return;
                }

                // Prepare the output XML file path
                string outputXmlPath = Path.Combine(Directory.GetCurrentDirectory(), "named_ranges.xml");
                Console.WriteLine($"Generating XML representation at \"{outputXmlPath}\"...");

                // Write XML using XmlWriter for proper escaping and formatting
                XmlWriterSettings settings = new XmlWriterSettings
                {
                    Indent = true,
                    IndentChars = "  ",
                    NewLineOnAttributes = false,
                    Encoding = System.Text.Encoding.UTF8
                };

                using (XmlWriter writer = XmlWriter.Create(outputXmlPath, settings))
                {
                    writer.WriteStartDocument();
                    writer.WriteStartElement("NamedRanges");

                    foreach (Aspose.Cells.Range range in namedRanges)
                    {
                        // Guard against null or empty names
                        if (string.IsNullOrEmpty(range.Name))
                            continue;

                        // Build a full reference: SheetName!Address
                        string sheetName = range.Worksheet?.Name ?? "UnknownSheet";
                        string address = range.Address ?? string.Empty;
                        string fullReference = $"{sheetName}!{address}";

                        writer.WriteStartElement("NamedRange");
                        writer.WriteElementString("Name", range.Name);
                        writer.WriteElementString("Reference", fullReference);
                        writer.WriteEndElement(); // NamedRange
                    }

                    writer.WriteEndElement(); // NamedRanges
                    writer.WriteEndDocument();
                }

                Console.WriteLine("XML generation completed successfully.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An error occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <returns>A Workbook instance populated with sample data.</returns>
        private static Workbook CreateSampleWorkbook()
        {
            try
            {
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];
                ws.Name = "SampleSheet";

                // Populate some data
                ws.Cells["A1"].PutValue("Product");
                ws.Cells["B1"].PutValue("Quantity");
                ws.Cells["A2"].PutValue("Apple");
                ws.Cells["B2"].PutValue(50);
                ws.Cells["A3"].PutValue("Banana");
                ws.Cells["B3"].PutValue(30);
                ws.Cells["A4"].PutValue("Cherry");
                ws.Cells["B4"].PutValue(20);

                // Create named ranges
                ws.Cells.CreateRange("A1:B1").Name = "Header";
                ws.Cells.CreateRange("A2:B4").Name = "Data";

                // Create a table (ListObject) and give it a display name
                int tableIndex = ws.ListObjects.Add(0, 0, 4, 2, true);
                ws.ListObjects[tableIndex].DisplayName = "ProductTable";

                return wb;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Failed to create sample workbook: {ex.Message}");
                throw;
            }
        }
    }
}
