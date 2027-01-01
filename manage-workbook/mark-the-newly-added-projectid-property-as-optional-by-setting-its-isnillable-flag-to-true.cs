// Title: Mark a custom ContentTypeProperty as optional (IsNillable) in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set IsNillable true for a custom workbook property | How to make a ContentTypeProperty optional in an Excel file using Aspose.Cells | Add ProjectId custom property and enable nillable flag with Aspose.Cells .NET | Make custom content type property nullable in Aspose.Cells workbook | Set optional flag on custom property before saving workbook Aspose.Cells
// Tags: set IsNillable on ContentTypeProperty Aspose.Cells | add nullable custom property workbook Aspose.Cells | ContentTypeProperties nillable flag C# | Aspose.Cells custom property nillable | Workbook save with ProjectId nillable property

using System;
using Aspose.Cells;
using Aspose.Cells.Properties;

// The example creates a new Workbook, adds a custom ContentTypeProperty named "ProjectId" with type "text", retrieves the property, sets its IsNillable flag to true to make it optional, optionally assigns a value, saves the workbook as an .xlsx file, and prints the file path and IsNillable status.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Add the newly introduced ProjectId property.
            // Using the overload that also specifies the type (e.g., "text").
            workbook.ContentTypeProperties.Add("ProjectId", "", "text");

            // Retrieve the ProjectId property from the collection.
            ContentTypeProperty projectIdProperty = workbook.ContentTypeProperties["ProjectId"];

            // Mark the property as optional by setting IsNillable to true.
            projectIdProperty.IsNillable = true;

            // Optionally assign a value to the property (demonstration purpose).
            projectIdProperty.Value = "12345";

            // Save the workbook to verify that the property is persisted.
            string outputFile = "ProjectIdOptionalDemo.xlsx";
            workbook.Save(outputFile, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved to '{outputFile}'.");
            Console.WriteLine($"ProjectId IsNillable: {projectIdProperty.IsNillable}");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
