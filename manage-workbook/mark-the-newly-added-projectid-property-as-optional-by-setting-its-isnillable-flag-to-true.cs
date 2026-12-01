// Title: Mark a custom ProjectId ContentType property as optional (IsNillable) in an Excel workbook using Aspose.Cells for .NET
// Common Searches: Aspose.Cells set custom content type property IsNillable C# | make ProjectId metadata optional in Excel file with Aspose.Cells | C# Aspose.Cells add optional custom property to workbook | how to mark workbook property as nillable using Aspose.Cells .NET | set optional flag for custom Excel property Aspose.Cells
// Tags: Aspose.Cells ContentTypeProperties optional flag | C# add nillable custom property to Excel file | Excel workbook metadata optional property Aspose.Cells | set IsNillable on ContentTypeProperty Aspose.Cells | custom ProjectId property Excel Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Properties;

// The example creates a new Workbook, adds a custom ContentType property named "ProjectId" with an empty string value, sets its IsNillable flag to true to make the property optional, prints the property details, and saves the workbook as ProjectIdOptionalDemo.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Add the newly introduced ProjectId property.
            // Here we add it with an empty string value and specify its type as "string".
            // Adjust the type if a different data type is required.
            workbook.ContentTypeProperties.Add("ProjectId", "", "string");

            // Retrieve the added property
            ContentTypeProperty projectIdProperty = workbook.ContentTypeProperties["ProjectId"];

            // Mark the ProjectId property as optional (nillable)
            projectIdProperty.IsNillable = true;

            // Output the current state to the console for verification
            Console.WriteLine($"Property Name   : {projectIdProperty.Name}");
            Console.WriteLine($"Property Value  : {projectIdProperty.Value}");
            Console.WriteLine($"Property Type   : {projectIdProperty.Type}");
            Console.WriteLine($"IsNillable (optional) : {projectIdProperty.IsNillable}");

            // Save the workbook to disk
            string outputFile = "ProjectIdOptionalDemo.xlsx";
            workbook.Save(outputFile);
            Console.WriteLine($"Workbook saved successfully to '{outputFile}'.");
        }
        catch (Exception ex)
        {
            // Any unexpected errors are written to the console.
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
