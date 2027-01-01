using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Load the workbook from a file
        Workbook workbook = new Workbook("input.xlsx");

        string reviewer = string.Empty;

        try
        {
            // Access the custom document properties collection
            var customProps = workbook.CustomDocumentProperties;

            // Check if the "Reviewer" property exists
            if (customProps.Contains("Reviewer"))
            {
                // Retrieve the value of the "Reviewer" property
                reviewer = customProps["Reviewer"].Value?.ToString();
                Console.WriteLine($"Reviewer: {reviewer}");
            }
            else
            {
                Console.WriteLine("Custom property 'Reviewer' not found.");
            }
        }
        catch (Exception ex)
        {
            // Handle any errors that occur while reading the property
            Console.WriteLine($"Error reading custom property: {ex.Message}");
        }
    }
}