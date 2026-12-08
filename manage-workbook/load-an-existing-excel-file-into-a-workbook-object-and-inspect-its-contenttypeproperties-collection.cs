// Title: Load an Excel workbook from file and enumerate its ContentTypeProperties collection using Aspose.Cells for .NET (C#)
// Common Searches: how to load an Excel file into an Aspose.Cells Workbook and read content type properties in C# | C# Aspose.Cells sample to enumerate ContentTypePropertyCollection after opening a workbook | retrieve custom content‑type metadata from an existing Excel workbook using Aspose.Cells | list all ContentTypeProperties of a workbook with Aspose.Cells .NET API | example code for reading ContentTypeProperties from an Excel file with Aspose.Cells
// Tags: load workbook with Aspose.Cells C# | read ContentTypeProperties Aspose.Cells | enumerate ContentTypePropertyCollection .NET | inspect custom content‑type metadata Excel | Aspose.Cells workbook content‑type enumeration

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Properties;

// The example program loads an Excel file (specified via command‑line argument or defaulting to input.xlsx) into an Aspose.Cells Workbook, accesses its ContentTypeProperties collection, prints the total count, and iterates through each ContentTypeProperty to display its Name, Value, Type, and IsNillable flags, with handling for missing files and runtime exceptions.
class Program
{
    /// <param name="args">
    /// Optional command‑line argument specifying the path to the Excel file.
    /// If omitted, the program looks for "input.xlsx" in the current directory.
    /// </param>
    static void Main(string[] args)
    {
        // Determine the file to load.
        string filePath = args.Length > 0 ? args[0] : "input.xlsx";

        // Verify that the file exists before attempting to load it.
        if (!File.Exists(filePath))
        {
            Console.WriteLine($"Error: The file \"{filePath}\" was not found.");
            return;
        }

        try
        {
            // Load the workbook from the specified file.
            using (Workbook workbook = new Workbook(filePath))
            {
                Console.WriteLine($"Workbook successfully loaded from \"{filePath}\".");

                // Retrieve the collection of content‑type properties.
                ContentTypePropertyCollection ctProps = workbook.ContentTypeProperties;

                Console.WriteLine($"ContentTypeProperties count: {ctProps.Count}");

                // Iterate through each property and display its details.
                for (int i = 0; i < ctProps.Count; i++)
                {
                    ContentTypeProperty prop = ctProps[i];
                    Console.WriteLine($"Property [{i}]:");
                    Console.WriteLine($"  Name       : {prop.Name}");
                    Console.WriteLine($"  Value      : {prop.Value}");
                    Console.WriteLine($"  Type       : {prop.Type}");
                    Console.WriteLine($"  IsNillable : {prop.IsNillable}");
                }
            }
        }
        catch (Exception ex)
        {
            // Output any exception details to aid debugging.
            Console.WriteLine("An exception occurred while processing the workbook:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}
