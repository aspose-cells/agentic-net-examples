// Title: Add or update an integer custom document property "ProjectId" in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells add integer custom document property to existing .xlsx file | How to set or modify a custom property named ProjectId in an Excel workbook with Aspose.Cells | Aspose.Cells example for checking and updating a custom document property in C# | Save Excel workbook with new numeric custom property using Aspose.Cells .NET | Load workbook, add custom property number, and save as new file with Aspose.Cells
// Tags: add integer custom document property Aspose.Cells | update existing custom property Excel C# | custom document properties number Aspose.Cells .NET | save workbook with new custom property .xlsx | check custom property existence Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Properties;

// The sample loads an existing Excel file, accesses its custom document properties, adds a numeric property called "ProjectId" or updates it if present, and saves the workbook to a new .xlsx file while preserving the original.
class Program
{
    static void Main(string[] args)
    {
        // Determine the input Excel file path.
        // If a path is supplied as a command‑line argument it is used,
        // otherwise the program expects a file named "input.xlsx" in the working directory.
        string inputPath = args.Length > 0 ? args[0] : "input.xlsx";

        if (!File.Exists(inputPath))
        {
            Console.Error.WriteLine($"Error: The file \"{inputPath}\" was not found.");
            return;
        }

        try
        {
            // Load the workbook from the specified file.
            Workbook workbook = new Workbook(inputPath);

            // Access the collection of custom document properties.
            CustomDocumentPropertyCollection customProps = workbook.Worksheets.CustomDocumentProperties;

            // Define the integer identifier for the project.
            // In a real scenario this could be read from a database, another file, or passed via args.
            int projectId = 12345;
            const string propertyName = "ProjectId";

            // Add the property if it does not exist; otherwise update its value.
            if (customProps.Contains(propertyName))
            {
                DocumentProperty existingProp = customProps[propertyName];
                existingProp.Value = projectId;
                Console.WriteLine($"Updated existing custom property \"{propertyName}\" to {projectId}.");
            }
            else
            {
                // The overload Add(string, int) creates a property of type PropertyType.Number.
                customProps.Add(propertyName, projectId);
                Console.WriteLine($"Added custom property \"{propertyName}\" with value {projectId}.");
            }

            // Save the modified workbook to a new file to avoid overwriting the original.
            string outputPath = Path.Combine(
                Path.GetDirectoryName(inputPath) ?? string.Empty,
                Path.GetFileNameWithoutExtension(inputPath) + "_withProjectId.xlsx");

            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            // Report any unexpected errors.
            Console.Error.WriteLine($"An exception occurred: {ex.Message}");
        }
    }
}
