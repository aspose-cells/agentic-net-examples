// Title: Add a custom XML part with a GUID to an Excel workbook and retrieve it by ID using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells add custom XML part with GUID to .xlsx file | retrieve custom XML part by ID after saving workbook using Aspose.Cells | set unique identifier for CustomXmlPart in Aspose.Cells .NET | select custom XML part by GUID in loaded workbook Aspose.Cells example | store and read metadata XML in Excel using Aspose.Cells CustomXmlParts
// Tags: custom XML part addition Aspose.Cells C# | assign GUID to CustomXmlPart Aspose.Cells | select CustomXmlPart by ID Aspose.Cells | metadata storage in Excel workbook using XML Aspose.Cells | load workbook and retrieve custom XML part Aspose.Cells

using System;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Markup;

namespace CustomXmlPartDemo
{
    // The example creates a new Workbook, builds an XML metadata string, converts it to UTF‑8 bytes, and adds it as a custom XML part via Workbook.CustomXmlParts.Add. A GUID is generated and assigned to the part's ID property. After saving and reloading the workbook, CustomXmlParts.SelectByID is used with the same GUID to fetch the part, the byte data is converted back to a string, and the retrieved XML is verified against the original.
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the workbook file
            const string workbookPath = "CustomXmlPartDemo.xlsx";

            // Create a new workbook
            Workbook workbook = new Workbook();

            // Prepare XML data (metadata) to store in the custom XML part
            string xmlData = @"<Metadata>
    <Author>John Doe</Author>
    <Created>" + DateTime.UtcNow.ToString("o") + @"</Created>
    <Description>Sample custom XML part added via Aspose.Cells</Description>
</Metadata>";

            // Convert XML string to UTF-8 byte array
            byte[] dataBytes = Encoding.UTF8.GetBytes(xmlData);

            // Optional: you can also provide a schema; for this demo we omit it (null)
            byte[] schemaBytes = null;

            // Add the custom XML part to the workbook
            // The Add method returns the index of the newly added part
            int partIndex = workbook.CustomXmlParts.Add(dataBytes, schemaBytes);

            // Retrieve the part object to set its unique identifier (ID)
            CustomXmlPart customPart = workbook.CustomXmlParts[partIndex];

            // Generate a GUID to serve as the unique identifier
            string uniqueId = Guid.NewGuid().ToString();
            customPart.ID = uniqueId;

            Console.WriteLine("Custom XML part added.");
            Console.WriteLine($"Assigned ID: {uniqueId}");
            Console.WriteLine("Stored XML Data:");
            Console.WriteLine(xmlData);
            Console.WriteLine();

            // Save the workbook to disk
            workbook.Save(workbookPath);
            Console.WriteLine($"Workbook saved to '{workbookPath}'.");
            Console.WriteLine();

            // -----------------------------------------------------------------
            // Now reload the workbook and retrieve the custom XML part by its ID
            // -----------------------------------------------------------------
            Workbook loadedWorkbook = new Workbook(workbookPath);

            // Use SelectByID to fetch the part
            CustomXmlPart retrievedPart = loadedWorkbook.CustomXmlParts.SelectByID(uniqueId);

            if (retrievedPart == null)
            {
                Console.WriteLine($"ERROR: Could not find a custom XML part with ID '{uniqueId}'.");
                return;
            }

            // Convert the stored byte[] back to string for display
            string retrievedXml = Encoding.UTF8.GetString(retrievedPart.Data);

            Console.WriteLine("Custom XML part retrieved after reload:");
            Console.WriteLine($"ID: {retrievedPart.ID}");
            Console.WriteLine("XML Data:");
            Console.WriteLine(retrievedXml);
            Console.WriteLine();

            // Verify that the retrieved data matches the original
            bool dataMatches = xmlData == retrievedXml;
            Console.WriteLine($"Data matches original: {dataMatches}");

            // Keep console window open when run from IDE
            Console.WriteLine("\nPress any key to exit...");
            Console.ReadKey();
        }
    }
}
