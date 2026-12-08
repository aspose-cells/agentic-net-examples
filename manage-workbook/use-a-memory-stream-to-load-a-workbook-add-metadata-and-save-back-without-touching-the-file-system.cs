// Title: Add a custom document property to an Excel workbook using Aspose.Cells in C# with only MemoryStream operations
// Common Searches: how to add a custom document property to an Excel file using Aspose.Cells without writing to disk in C# | using Aspose.Cells MemoryStream to modify workbook metadata and save back in .NET | Aspose.Cells C# load workbook from stream, update document properties, and get a new stream | example of WorkbookMetadata with DocumentProperties and MemoryStream in Aspose.Cells | in‑memory Excel workbook metadata update using Aspose.Cells for .NET
// Tags: Aspose.Cells add custom document property | MemoryStream workbook manipulation Aspose.Cells | WorkbookMetadata DocumentProperties C# | save Excel to stream Aspose.Cells | in‑memory Excel metadata update

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Metadata;
using Aspose.Cells.Properties;

namespace AsposeCellsMetadataDemo
{
    // The example creates a simple workbook, writes it to a MemoryStream, loads its document‑property metadata via WorkbookMetadata with MetadataOptions, adds a custom document property, saves the modified workbook to a new MemoryStream, and reloads it to verify that both the custom and built‑in properties are persisted—all without touching the file system.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a simple workbook in memory
                Workbook originalWorkbook = new Workbook();
                Worksheet sheet = originalWorkbook.Worksheets[0];
                sheet.Cells["A1"].PutValue("Hello, Aspose!");
                // Add a built‑in property for demonstration
                originalWorkbook.BuiltInDocumentProperties.Author = "Demo Author";

                // 2. Save the workbook to a memory stream
                using (MemoryStream workbookStream = new MemoryStream())
                {
                    originalWorkbook.Save(workbookStream, SaveFormat.Xlsx);
                    workbookStream.Position = 0; // Reset for reading

                    // 3. Prepare metadata options (we want to work with document properties)
                    MetadataOptions metaOptions = new MetadataOptions(MetadataType.DocumentProperties);

                    // 4. Load metadata from the stream
                    WorkbookMetadata metadata = new WorkbookMetadata(workbookStream, metaOptions);

                    // 5. Add a custom document property
                    metadata.CustomDocumentProperties.Add("MyCustomProp", "CustomValue");

                    // 6. Save the modified workbook (including metadata) to a new memory stream
                    using (MemoryStream updatedStream = new MemoryStream())
                    {
                        metadata.Save(updatedStream);
                        updatedStream.Position = 0; // Reset for reading

                        // 7. Load the updated workbook to verify the custom property
                        Workbook updatedWorkbook = new Workbook(updatedStream);
                        var customProp = updatedWorkbook.CustomDocumentProperties["MyCustomProp"];
                        Console.WriteLine($"Custom Property 'MyCustomProp' Value: {customProp?.Value ?? "Not Found"}");

                        // Optional: display a built‑in property to show it persisted
                        Console.WriteLine($"Built‑in Author Property: {updatedWorkbook.BuiltInDocumentProperties.Author}");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
