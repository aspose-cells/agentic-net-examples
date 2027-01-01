using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Add custom application metadata via custom document properties
            workbook.CustomDocumentProperties.Add("ApplicationName", "MyAsposeApp");
            workbook.CustomDocumentProperties.Add("ApplicationVersion", "2.5.0");

            // Save the workbook
            string filePath = "MetadataDemo.xlsx";
            workbook.Save(filePath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{filePath}'.");

            // Verify that the file exists before loading
            if (!File.Exists(filePath))
            {
                Console.WriteLine($"Error: File '{filePath}' was not found.");
                return;
            }

            // Load the saved workbook
            Workbook loadedWorkbook = new Workbook(filePath);

            // Retrieve custom document properties
            var customProps = loadedWorkbook.CustomDocumentProperties;

            // Access the application metadata fields safely
            string appName = customProps["ApplicationName"]?.ToString() ?? "N/A";
            string appVersion = customProps["ApplicationVersion"]?.ToString() ?? "N/A";

            // Output the results for confirmation
            Console.WriteLine($"ApplicationName: {appName}");
            Console.WriteLine($"ApplicationVersion: {appVersion}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}