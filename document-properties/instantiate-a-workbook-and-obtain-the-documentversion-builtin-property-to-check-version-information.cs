using Aspose.Cells;
using System;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook instance
            Workbook workbook = new Workbook();

            // Retrieve the built‑in property "DocumentVersion"
            var docVersionProp = workbook.BuiltInDocumentProperties["DocumentVersion"];
            string documentVersion = (docVersionProp != null && docVersionProp.Value != null)
                ? docVersionProp.Value.ToString()
                : "N/A";

            // Display the version information
            Console.WriteLine($"Document Version: {documentVersion}");
        }
        catch (Exception ex)
        {
            // Handle any unexpected errors gracefully
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}