// Title: How to serialize a workbook's custom XML part to a UTF-8 string and log its content using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# convert custom XML part byte array to string for debugging | read custom XML part data from an Excel workbook with Aspose.Cells .NET | log XML schema of a custom XML part in a workbook using Aspose.Cells | display custom XML parts content in console with Aspose.Cells for .NET | debug custom XML parts in an Excel file using Aspose.Cells C# example
// Tags: custom xml part to string Aspose.Cells | log custom xml data C# Aspose.Cells | retrieve custom xml schema Aspose.Cells .NET | debug workbook custom xml Aspose.Cells | serialize custom xml part Excel Aspose.Cells

using System;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Markup;

namespace AsposeCellsCustomXmlDebug
{
    // The example loads an Excel workbook (or creates one), adds a sample custom XML part if none exist, then iterates through all CustomXmlParts, converting each part's Data byte array to a UTF-8 string for console logging, optionally logs the associated SchemaData, and finally saves the workbook to a temporary file for verification.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                Workbook workbook;

                if (args.Length > 0)
                {
                    // Load workbook from the first argument if the file exists
                    string inputPath = args[0];
                    if (!File.Exists(inputPath))
                    {
                        Console.Error.WriteLine($"Input file not found: {inputPath}");
                        return;
                    }

                    Console.WriteLine($"Loading workbook from: {inputPath}");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    // No input file supplied – create a workbook and add a custom XML part for demonstration
                    Console.WriteLine("No input file supplied. Creating a sample workbook with a custom XML part.");

                    workbook = new Workbook();

                    // Sample XML data
                    string xmlData = @"<MyData xmlns=""http://example.com/ns""><Item>Sample</Item></MyData>";

                    // Sample XML schema (optional)
                    string xmlSchema = @"<?xml version=""1.0"" encoding=""UTF-8""?>
<xs:schema xmlns:xs=""http://www.w3.org/2001/XMLSchema"" targetNamespace=""http://example.com/ns"" xmlns=""http://example.com/ns"" elementFormDefault=""qualified"">
  <xs:element name=""MyData"">
    <xs:complexType>
      <xs:sequence>
        <xs:element name=""Item"" type=""xs:string""/>
      </xs:sequence>
    </xs:complexType>
  </xs:element>
</xs:schema>";

                    // Convert strings to UTF-8 byte arrays as required by the API
                    byte[] dataBytes = Encoding.UTF8.GetBytes(xmlData);
                    byte[] schemaBytes = Encoding.UTF8.GetBytes(xmlSchema);

                    // Add the custom XML part using byte[] overloads
                    int partIndex = workbook.CustomXmlParts.Add(dataBytes, schemaBytes);
                    Console.WriteLine($"Custom XML part added at index {partIndex}.");
                }

                // Ensure there is at least one custom XML part
                if (workbook.CustomXmlParts.Count == 0)
                {
                    Console.WriteLine("The workbook does not contain any custom XML parts.");
                }
                else
                {
                    Console.WriteLine($"Workbook contains {workbook.CustomXmlParts.Count} custom XML part(s).");

                    for (int i = 0; i < workbook.CustomXmlParts.Count; i++)
                    {
                        CustomXmlPart part = workbook.CustomXmlParts[i];

                        // Convert the stored byte[] to a string for logging
                        string xmlContent = part.Data != null ? Encoding.UTF8.GetString(part.Data) : string.Empty;

                        if (string.IsNullOrEmpty(xmlContent))
                        {
                            Console.WriteLine($"Custom XML part at index {i} has empty Data property.");
                        }
                        else
                        {
                            Console.WriteLine($"--- Custom XML Part #{i} (ID: {part.ID}) ---");
                            Console.WriteLine(xmlContent);
                            Console.WriteLine($"--- End of Part #{i} ---");
                        }

                        // Log the associated schema if present
                        if (part.SchemaData != null && part.SchemaData.Length > 0)
                        {
                            string schemaContent = Encoding.UTF8.GetString(part.SchemaData);
                            Console.WriteLine($"--- Schema for Part #{i} ---");
                            Console.WriteLine(schemaContent);
                            Console.WriteLine($"--- End of Schema #{i} ---");
                        }
                    }
                }

                // Optional: Save the workbook to a temporary file for further inspection
                string tempPath = "DebugWorkbook_Output.xlsx";
                workbook.Save(tempPath);
                Console.WriteLine($"Workbook saved to {tempPath} (for verification).");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
