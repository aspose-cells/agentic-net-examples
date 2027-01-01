// Title: Embedding an OLE object in an Excel worksheet and storing custom JSON metadata via OleObject.AlternativeText using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# example to set OleObject.AlternativeText with a JSON string | how to retrieve custom metadata from an embedded OLE object in an Excel file using Aspose.Cells | store and read JSON metadata in the AlternativeText property of an OLE object with .NET | embedding a text file as an OLE object and adding metadata in Aspose.Cells workbook | parse AlternativeText JSON from an OLE object after loading the workbook in C#
// Tags: embed OLE object Aspose.Cells C# | OleObject AlternativeText JSON metadata | store custom metadata Excel OLE object | retrieve OLE object metadata .NET | Aspose.Cells workbook OLE handling | parse AlternativeText JSON C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace OleObjectMetadataDemo
{
    // The example creates a temporary folder, writes a text file, reads its bytes, and uses Aspose.Cells to generate a new workbook. An OLE object containing the file data is added to a worksheet, its ProgID and DisplayAsIcon are configured, and a JSON string is assigned to the OleObject.AlternativeText property as custom metadata. After saving, the workbook is reloaded, the AlternativeText value is read back, and the JSON is parsed with System.Text.Json to demonstrate how to store and retrieve custom metadata in an embedded OLE object.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for temporary files
            string tempFolder = Path.Combine(Path.GetTempPath(), "OleObjectMetadataDemo");
            Directory.CreateDirectory(tempFolder);

            string textFilePath = Path.Combine(tempFolder, "SampleData.txt");
            string workbookPath = Path.Combine(tempFolder, "MetadataDemo.xlsx");

            // Create a simple text file that will be embedded as an OLE object
            File.WriteAllText(textFilePath, "This is sample embedded content.");

            // Read the file bytes
            byte[] embeddedData = File.ReadAllBytes(textFilePath);

            // Custom metadata to store in AlternativeText (could be JSON, XML, etc.)
            string customMetadata = "{\"Author\":\"John Doe\",\"Created\":\"2023-10-01\",\"Description\":\"Sample embedded text file\"}";

            // -------------------- Create workbook and embed OLE object --------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Data";

            // Add the OLE object to the worksheet.
            // Parameters: upperLeftRow, upperLeftColumn, height (pixels), width (pixels), object data
            int oleIndex = sheet.OleObjects.Add(5, 2, 150, 200, embeddedData);
            OleObject oleObject = sheet.OleObjects[oleIndex];

            // Set properties of the OLE object
            oleObject.ProgID = "Word.Document.12"; // ProgID for a generic document; adjust as needed
            oleObject.DisplayAsIcon = true;        // Show as an icon
            oleObject.AlternativeText = customMetadata; // Store custom metadata

            // Save the workbook
            workbook.Save(workbookPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to: {workbookPath}");

            // -------------------- Reload workbook and retrieve metadata --------------------
            Workbook loadedWorkbook = new Workbook(workbookPath);
            Worksheet loadedSheet = loadedWorkbook.Worksheets[0];

            if (loadedSheet.OleObjects.Count == 0)
            {
                Console.WriteLine("No OLE objects found in the loaded workbook.");
                return;
            }

            OleObject loadedOle = loadedSheet.OleObjects[0];
            string retrievedMetadata = loadedOle.AlternativeText;

            Console.WriteLine("Retrieved custom metadata from AlternativeText:");
            Console.WriteLine(retrievedMetadata);

            // Optional: parse the JSON metadata (requires System.Text.Json in .NET Core 3.0+)
            try
            {
                var jsonDoc = System.Text.Json.JsonDocument.Parse(retrievedMetadata);
                Console.WriteLine("\nParsed metadata values:");
                foreach (var property in jsonDoc.RootElement.EnumerateObject())
                {
                    Console.WriteLine($"{property.Name}: {property.Value.GetString()}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to parse metadata as JSON: {ex.Message}");
            }

            // Clean up temporary files (optional)
            // File.Delete(textFilePath);
            // File.Delete(workbookPath);
            // Directory.Delete(tempFolder, true);
        }
    }
}
