using Aspose.Cells;
using System;
using System.IO;

class Program
{
    static void Main()
    {
        const string inputPath = "input.xlsx";
        const string outputPath = "output.xlsx";

        try
        {
            // Verify that the input file exists to avoid FileNotFoundException
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The input file \"{inputPath}\" was not found.");
                return;
            }

            // Load the workbook from the existing file
            Workbook workbook = new Workbook(inputPath);

            // Access the collection of custom document properties (type inferred with var)
            var customProps = workbook.CustomDocumentProperties;

            // Add the custom property "ClientName" if it does not already exist
            if (!customProps.Contains("ClientName"))
            {
                // Replace "Acme Corp" with the desired client name value
                customProps.Add("ClientName", "Acme Corp");
            }

            // Save the workbook to a new file (or overwrite the original)
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            // Handle any unexpected errors gracefully
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}