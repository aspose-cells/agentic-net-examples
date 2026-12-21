// Title: Add or update a "ProcessedDate" custom document property with the current DateTime in an Excel workbook using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# add custom document property with current date and time | Set or update a custom property named ProcessedDate in an existing Excel file using Aspose.Cells | Create a new workbook and add a DateTime custom property with Aspose.Cells .NET | Check for existing custom document property and modify its value in Aspose.Cells | Save Excel workbook after adding custom metadata with Aspose.Cells
// Tags: add custom document property Aspose.Cells | update DateTime custom property Excel | custom property ProcessedDate .NET | load or create workbook Aspose.Cells | save workbook with custom metadata Aspose

using System;
using Aspose.Cells;
using Aspose.Cells.Properties;

namespace AsposeCellsCustomPropertyDemo
{
    // The program loads an existing Excel file or creates a new workbook, accesses its custom document properties via workbook.Worksheets.CustomDocumentProperties, adds or updates a property named "ProcessedDate" with DateTime.Now, and saves the workbook to the specified output path.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths.
            // If an input file is supplied as the first argument, use it; otherwise create a new workbook.
            string inputPath = args.Length > 0 ? args[0] : string.Empty;
            string outputPath = args.Length > 1 ? args[1] : "ProcessedWorkbook.xlsx";

            Workbook workbook = null;

            try
            {
                if (!string.IsNullOrWhiteSpace(inputPath) && System.IO.File.Exists(inputPath))
                {
                    // Load existing workbook.
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from '{inputPath}'.");
                }
                else
                {
                    // Create a new workbook if no valid input file is provided.
                    workbook = new Workbook();
                    Console.WriteLine("Created a new workbook.");
                }

                // Access the custom document properties collection.
                // The collection is available via the Worksheets property.
                CustomDocumentPropertyCollection customProps = workbook.Worksheets.CustomDocumentProperties;

                // Add or update the "ProcessedDate" custom property with the current DateTime.
                // The Add overload that accepts (string name, DateTime value) creates a DateTime property.
                // If the property already exists, we replace its value.
                const string propertyName = "ProcessedDate";

                // Check if the property already exists.
                if (customProps.Contains(propertyName))
                {
                    // Update existing property.
                    DocumentProperty existingProp = customProps[propertyName];
                    existingProp.Value = DateTime.Now;
                    Console.WriteLine($"Updated existing custom property '{propertyName}' with current date/time.");
                }
                else
                {
                    // Add new property.
                    customProps.Add(propertyName, DateTime.Now);
                    Console.WriteLine($"Added custom property '{propertyName}' with current date/time.");
                }

                // Save the workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
