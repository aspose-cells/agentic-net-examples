// Title: How to filter and list DateTime‑type custom document properties in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# code to read custom document properties of type DateTime from an .xlsx using Aspose.Cells | Aspose.Cells filter custom properties by DateTime and output ISO 8601 format | Retrieve DateTime custom properties from Excel file with Aspose.Cells .NET API | Example of enumerating DateTime custom document properties in a workbook using Aspose.Cells | How to handle missing workbook file when reading custom properties with Aspose.Cells C#
// Tags: Aspose.Cells enumerate custom document properties | C# read DateTime metadata from Excel workbook | convert custom property DateTime to ISO 8601 Aspose | validate workbook existence Aspose.Cells C# | custom property type detection Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace CustomPropertyDateTimeFilter
{
    // The sample loads an Excel workbook, accesses its CustomDocumentProperties collection, and iterates through each property. It prints the name and ISO‑8601 formatted value of properties whose value is a DateTime instance or a string that can be parsed to DateTime. Warnings are shown for properties that cannot be processed, and a friendly message appears when no DateTime properties are found. The code also checks for a missing file and reports an error before attempting to load the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the input file path.
            string inputPath;
            if (args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
            {
                inputPath = args[0];
            }
            else
            {
                // Default file name in the same folder as the executable.
                inputPath = "input.xlsx";
                Console.WriteLine($"No file path supplied. Trying default path: {inputPath}");
            }

            // Verify that the file exists before attempting to load.
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Access the collection of custom document properties.
                var customProps = workbook.CustomDocumentProperties;

                Console.WriteLine($"Custom Document Properties in \"{inputPath}\":");

                bool anyDateTime = false;

                // Iterate through each custom property.
                foreach (var prop in customProps)
                {
                    try
                    {
                        // If the property value is a DateTime instance, use it directly.
                        if (prop.Value is DateTime dtValue)
                        {
                            anyDateTime = true;
                            Console.WriteLine($"  Name: {prop.Name}");
                            Console.WriteLine($"  Value: {dtValue:O}"); // ISO 8601 format
                            Console.WriteLine();
                        }
                        // Otherwise, attempt to convert string representations to DateTime.
                        else if (prop.Value is string str && DateTime.TryParse(str, out dtValue))
                        {
                            anyDateTime = true;
                            Console.WriteLine($"  Name: {prop.Name}");
                            Console.WriteLine($"  Value: {dtValue:O}");
                            Console.WriteLine();
                        }
                    }
                    catch (Exception propEx)
                    {
                        Console.WriteLine($"  [Warning] Could not process property \"{prop.Name}\": {propEx.Message}");
                    }
                }

                if (!anyDateTime)
                {
                    Console.WriteLine("  No custom properties of DateTime type were found.");
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
