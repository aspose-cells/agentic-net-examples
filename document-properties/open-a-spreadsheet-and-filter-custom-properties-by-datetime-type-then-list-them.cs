// Title: Read an Excel workbook and list only DateTime custom document properties with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# filter custom document properties by DateTime | Get DateTime custom properties from an XLSX file using Aspose.Cells | How to enumerate DateTime values in Excel custom metadata with Aspose.Cells .NET | Retrieve workbook custom document properties of type DateTime in C# | Sample code to list DateTime custom properties in an Aspose.Cells workbook
// Tags: Aspose.Cells enumerate custom document properties | filter custom properties by DateTime Aspose.Cells | read Excel custom metadata C# | list DateTime properties in XLSX using Aspose | custom document properties DateTime Aspose.Cells .NET

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsCustomPropertiesDemo
{
    // The example loads an Excel file (creating a sample workbook with mixed custom properties if needed), accesses the CustomDocumentProperties collection, filters entries whose value is a DateTime, and prints each property's name with an ISO‑8601 formatted timestamp. It also shows how to add DateTime and non‑DateTime custom properties before saving the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the Excel file.
            string filePath = "CustomPropsDemo.xlsx";

            // Ensure the file exists. If not, create a sample workbook with various custom properties.
            if (!File.Exists(filePath))
            {
                try
                {
                    CreateSampleWorkbook(filePath);
                    Console.WriteLine($"Sample workbook created at '{Path.GetFullPath(filePath)}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to create sample workbook: {ex.Message}");
                    return;
                }
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(filePath);

                // Access the collection of custom document properties.
                var customProps = workbook.CustomDocumentProperties;

                bool foundDateTime = false;

                Console.WriteLine("DateTime custom properties in the workbook:");
                Console.WriteLine(new string('-', 50));

                // Iterate through all custom properties and filter those whose value is a DateTime.
                for (int i = 0; i < customProps.Count; i++)
                {
                    var prop = customProps[i];

                    // The Value property can hold any object. Check if it is a DateTime instance.
                    if (prop.Value is DateTime dtValue)
                    {
                        foundDateTime = true;
                        // Use the round‑trip ("o") format for an unambiguous representation.
                        Console.WriteLine($"{prop.Name}: {dtValue:o}");
                    }
                }

                if (!foundDateTime)
                {
                    Console.WriteLine("No custom properties of DateTime type were found.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
            }
        }

        /// <param name="path">File path where the workbook will be saved.</param>
        private static void CreateSampleWorkbook(string path)
        {
            // Create a new empty workbook.
            Workbook wb = new Workbook();

            // Add a simple worksheet with some data (optional, just to have content).
            Worksheet ws = wb.Worksheets[0];
            ws.Name = "Demo";
            ws.Cells["A1"].PutValue("Sample Data");
            ws.Cells["A2"].PutValue(123);

            // Add custom document properties.
            // Property with DateTime value.
            wb.CustomDocumentProperties.Add("CreatedOn", DateTime.Now);

            // Another DateTime property with a specific date.
            wb.CustomDocumentProperties.Add("ReviewDate", new DateTime(2023, 12, 31));

            // Non‑DateTime properties for contrast.
            wb.CustomDocumentProperties.Add("Author", "Jane Doe");
            wb.CustomDocumentProperties.Add("Version", 1.2);

            // Save the workbook.
            wb.Save(path, SaveFormat.Xlsx);
        }
    }
}
