using Aspose.Cells;
using System;
using System.Collections.Generic;

class Program
{
    static void Main()
    {
        // Load the workbook (replace with your actual file path)
        Workbook workbook = new Workbook("input.xlsx");

        // Access the custom document properties collection
        var customProps = workbook.CustomDocumentProperties;

        // Gather names of properties that start with "Temp_"
        List<string> namesToRemove = new List<string>();
        foreach (var prop in customProps)
        {
            if (prop.Name.StartsWith("Temp_", StringComparison.OrdinalIgnoreCase))
            {
                namesToRemove.Add(prop.Name);
            }
        }

        // Remove the identified temporary properties
        foreach (string name in namesToRemove)
        {
            customProps.Remove(name);
        }

        // Save the workbook after cleaning up the properties
        workbook.Save("output.xlsx");
    }
}