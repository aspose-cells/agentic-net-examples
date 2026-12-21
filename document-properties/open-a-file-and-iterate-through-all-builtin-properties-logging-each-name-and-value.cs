// Title: Enumerate all built‑in document properties of an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells enumerate built‑in document properties of an .xlsx file | How to get Excel workbook metadata such as author and created date with Aspose.Cells .NET | Iterate through BuiltInDocumentPropertyCollection in Aspose.Cells example | Retrieve and print all built‑in properties of a spreadsheet using Aspose.Cells API | Aspose.Cells .NET code sample for listing workbook document properties
// Tags: Aspose.Cells built-in property extraction | C# workbook metadata retrieval Aspose.Cells | Aspose.Cells document property enumeration | Excel .xlsx property listing with Aspose.Cells | Aspose.Cells document property access pattern

using System;
using Aspose.Cells;
using Aspose.Cells.Properties;

// The example loads an Excel workbook, accesses its BuiltInDocumentPropertyCollection, and iterates through each DocumentProperty, outputting the property name and value (or "null" if missing). It includes file‑existence validation and exception handling, demonstrating how to programmatically list all built‑in document properties of a spreadsheet using Aspose.Cells for .NET.
class Program
{
    static void Main(string[] args)
    {
        // Determine the input file path (first argument or default)
        string filePath = args.Length > 0 ? args[0] : "sample.xlsx";

        if (!System.IO.File.Exists(filePath))
        {
            Console.Error.WriteLine($"Error: File not found -> {filePath}");
            return;
        }

        try
        {
            // Load the workbook from the specified file
            Workbook workbook = new Workbook(filePath);

            // Access the collection of built‑in document properties
            BuiltInDocumentPropertyCollection builtInProps = workbook.BuiltInDocumentProperties;

            Console.WriteLine($"Built‑in document properties for \"{filePath}\":");

            // Iterate through each property and log its name and value
            foreach (DocumentProperty prop in builtInProps)
            {
                string valueText = prop.Value != null ? prop.Value.ToString() : "null";
                Console.WriteLine($"{prop.Name}: {valueText}");
            }
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"Exception occurred while processing the workbook: {ex.Message}");
        }
    }
}
