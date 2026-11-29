// Title: Add a custom XML part with a GUID to an Excel workbook and retrieve it using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# add custom XML part to workbook with GUID | How to retrieve a custom XML part by its ID in Aspose.Cells .NET | Store workbook metadata as a custom XML part using Aspose.Cells | Select custom XML part by unique identifier in Aspose.Cells C# | Example of adding and reading custom XML parts in Excel with Aspose.Cells
// Tags: add custom xml part Aspose.Cells | assign guid to custom xml part | select custom xml part by id Aspose.Cells | store workbook metadata xml Aspose.Cells | retrieve custom xml part from Excel .NET | custom xml parts workbook management

using System;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Markup;

namespace CustomXmlPartDemo
{
    // Demonstrates creating a workbook, adding a custom XML part that holds metadata, assigning a GUID as its identifier, saving the file, reloading it, and then locating and reading the same XML part using SelectByID with Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the workbook that will be saved and later reloaded
            const string outputPath = "CustomXmlDemo.xlsx";

            try
            {
                // 1. Create a new workbook
                Workbook workbook = new Workbook();

                // 2. Prepare XML data (metadata) to store in the custom XML part
                string xmlData = @"<Metadata>
    <Author>John Doe</Author>
    <Created>" + DateTime.UtcNow.ToString("o") + @"</Created>
    <Description>Sample custom XML part added via Aspose.Cells</Description>
</Metadata>";

                // Convert the XML string to UTF‑8 bytes
                byte[] dataBytes = Encoding.UTF8.GetBytes(xmlData);

                // 3. (Optional) Prepare an XML schema – not required for this demo, so pass null
                byte[] schemaBytes = null;

                // 4. Add the custom XML part to the workbook
                // The Add method returns the index of the newly added part
                int partIndex = workbook.CustomXmlParts.Add(dataBytes, schemaBytes);

                // 5. Retrieve the part object and assign a unique identifier (GUID)
                CustomXmlPart xmlPart = workbook.CustomXmlParts[partIndex];
                string uniqueId = Guid.NewGuid().ToString();
                xmlPart.ID = uniqueId;

                Console.WriteLine("Custom XML part added.");
                Console.WriteLine($"Assigned ID: {uniqueId}");
                Console.WriteLine("Stored XML content:");
                Console.WriteLine(xmlData);
                Console.WriteLine();

                // 6. Save the workbook to disk
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{Path.GetFullPath(outputPath)}'.");
                Console.WriteLine();

                // -----------------------------------------------------------------
                // 7. Reload the workbook to demonstrate retrieval of the custom part
                // -----------------------------------------------------------------
                Workbook loadedWorkbook = new Workbook(outputPath);

                // 8. Use the unique identifier to locate the custom XML part
                CustomXmlPart retrievedPart = loadedWorkbook.CustomXmlParts.SelectByID(uniqueId);

                if (retrievedPart == null)
                {
                    Console.WriteLine($"ERROR: No custom XML part found with ID '{uniqueId}'.");
                }
                else
                {
                    // 9. Convert the stored byte[] back to a string for display
                    string retrievedXml = Encoding.UTF8.GetString(retrievedPart.Data);
                    Console.WriteLine("Custom XML part successfully retrieved.");
                    Console.WriteLine($"Retrieved ID: {retrievedPart.ID}");
                    Console.WriteLine("Retrieved XML content:");
                    Console.WriteLine(retrievedXml);
                }
            }
            catch (Exception ex)
            {
                // Any unexpected exception will be printed to the console
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
