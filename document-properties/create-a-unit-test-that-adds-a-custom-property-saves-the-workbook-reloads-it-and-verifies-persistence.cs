// Title: C# unit test for adding a custom document property, saving and reloading an Excel workbook with Aspose.Cells
// Common Searches: how to write a C# unit test that adds a custom document property using Aspose.Cells | Aspose.Cells verify custom document property persists after saving workbook | C# example for adding and retrieving custom properties in an XLSX file with Aspose.Cells | unit testing custom document properties in Excel files using Aspose.Cells for .NET | save workbook to temporary file and check custom property value with Aspose.Cells
// Tags: add custom document property Aspose.Cells C# | custom property persistence Excel Aspose.Cells | save workbook to XLSX Aspose.Cells | load workbook and read custom properties Aspose.Cells | unit testing Aspose.Cells document properties

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Properties;

namespace AsposeCellsCustomPropertyTest
{
    // Demonstrates a C# unit test that creates a workbook, adds a string custom document property via Worksheets.CustomDocumentProperties, saves the file as XLSX to a temporary location, reloads the workbook, and asserts that the property and its value are retained, then cleans up the temporary file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                TestCustomPropertyPersistence();
                Console.WriteLine("All tests passed.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Test failed: {ex.Message}");
                Environment.Exit(1);
            }
        }

        private static void TestCustomPropertyPersistence()
        {
            // Define test data
            const string propertyName = "MyCustomProperty";
            const string propertyValue = "TestValue123";

            // Create a temporary file path
            string tempFile = Path.Combine(Path.GetTempPath(), $"CustomPropTest_{Guid.NewGuid()}.xlsx");

            try
            {
                // ---------- Step 1: Create workbook and add custom property ----------
                Workbook workbook = new Workbook();

                // Access the custom document property collection via the first worksheet
                CustomDocumentPropertyCollection customProps = workbook.Worksheets.CustomDocumentProperties;

                // Add the custom property (string type)
                customProps.Add(propertyName, propertyValue);

                // Verify that the property was added correctly before saving
                DocumentProperty addedProp = customProps[propertyName];
                if (addedProp == null)
                    throw new InvalidOperationException($"Property '{propertyName}' was not added to the collection.");
                if (!addedProp.Value?.ToString().Equals(propertyValue) ?? true)
                    throw new InvalidOperationException($"Property value mismatch before save. Expected '{propertyValue}', got '{addedProp.Value}'.");

                // Save the workbook to the temporary file
                workbook.Save(tempFile, SaveFormat.Xlsx);

                // ---------- Step 2: Reload workbook ----------
                Workbook loadedWorkbook = new Workbook(tempFile);
                CustomDocumentPropertyCollection loadedCustomProps = loadedWorkbook.Worksheets.CustomDocumentProperties;

                // ---------- Step 3: Verify persistence ----------
                DocumentProperty loadedProp = loadedCustomProps[propertyName];
                if (loadedProp == null)
                    throw new InvalidOperationException($"Property '{propertyName}' was not found after reloading the workbook.");

                string loadedValue = loadedProp.Value?.ToString();
                if (!propertyValue.Equals(loadedValue))
                    throw new InvalidOperationException($"Property value mismatch after reload. Expected '{propertyValue}', got '{loadedValue}'.");

                // If we reach this point, the test succeeded
                Console.WriteLine($"Custom property '{propertyName}' persisted correctly with value '{loadedValue}'.");
            }
            finally
            {
                // Clean up the temporary file
                if (File.Exists(tempFile))
                {
                    try
                    {
                        File.Delete(tempFile);
                    }
                    catch
                    {
                        // If deletion fails, ignore – the file will be cleaned up by the OS eventually.
                    }
                }
            }
        }
    }
}
