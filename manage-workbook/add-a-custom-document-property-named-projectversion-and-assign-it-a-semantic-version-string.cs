// Title: Add a custom document property named ProjectVersion with a semantic version string to an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# add ProjectVersion custom property to .xlsx | store semantic version string in Excel file using Aspose.Cells API | how to set custom document properties in a workbook with Aspose.Cells for .NET | retrieve custom property value after adding it with Aspose.Cells | save workbook with custom metadata using Aspose.Cells C#
// Tags: custom document property addition Aspose.Cells | semantic version metadata Excel workbook | ProjectVersion property Aspose.Cells C# | Aspose.Cells workbook custom properties handling | Excel .xlsx version information storage Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Properties;

// The example creates a new Workbook, accesses its CustomDocumentPropertyCollection, defines a semantic version string, adds a custom property called "ProjectVersion" with that value, verifies the addition by reading the property, and saves the workbook as an .xlsx file.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook (empty Excel file)
            Workbook workbook = new Workbook();

            // Get the collection of custom document properties for the workbook
            CustomDocumentPropertyCollection customProps = workbook.Worksheets.CustomDocumentProperties;

            // Define the semantic version string you want to store
            string semanticVersion = "1.2.3-beta+exp.sha.5114f85";

            // Add a custom document property named "ProjectVersion" with the version string
            // The overload Add(string name, string value) creates a property of type String
            customProps.Add("ProjectVersion", semanticVersion);

            // Retrieve the property to confirm it was added correctly
            DocumentProperty addedProp = customProps["ProjectVersion"];
            Console.WriteLine($"Added custom property: {addedProp.Name} = {addedProp.Value}");

            // Save the workbook to disk
            string outputFile = "ProjectVersionDemo.xlsx";
            workbook.Save(outputFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputFile}'.");
        }
        catch (Exception ex)
        {
            // Report any errors that occur during processing
            Console.Error.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
