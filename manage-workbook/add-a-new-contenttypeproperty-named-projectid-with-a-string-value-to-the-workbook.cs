// Title: Add a ProjectId ContentTypeProperty (string) to an Excel workbook with Aspose.Cells in C#
// Common Searches: Aspose.Cells C# add custom ContentTypeProperty to Excel workbook | set a string ContentTypeProperty called ProjectId in an .xlsx file using Aspose.Cells | make a ContentTypeProperty non‑nillable with Aspose.Cells .NET | how to use Workbook.ContentTypeProperties.Add to store metadata in Excel via C# | save workbook after adding custom metadata property with Aspose.Cells
// Tags: Workbook.ContentTypeProperties.Add string property | Aspose.Cells custom metadata property Excel | set IsNillable false content type property | C# add ProjectId property to workbook | save workbook with added ContentTypeProperty

using System;
using Aspose.Cells;
using Aspose.Cells.Properties;

// The example creates a new Workbook, adds a ContentTypeProperty named "ProjectId" with the string value "PRJ-001" and type "text", marks it as non‑nillable, and saves the file as ProjectWorkbook.xlsx using Aspose.Cells for .NET.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook (empty)
            Workbook workbook = new Workbook();

            // Add a new ContentTypeProperty named "ProjectId" with a string value.
            // Using the overload that also specifies the property type ("text").
            int propertyIndex = workbook.ContentTypeProperties.Add("ProjectId", "PRJ-001", "text");

            // Retrieve the added property to set additional attributes if needed.
            ContentTypeProperty projectIdProperty = workbook.ContentTypeProperties[propertyIndex];
            projectIdProperty.IsNillable = false; // value cannot be empty

            // Save the workbook to a file.
            string outputFile = "ProjectWorkbook.xlsx";
            workbook.Save(outputFile, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved successfully to '{outputFile}'.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
