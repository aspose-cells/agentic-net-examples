// Title: Add a custom XML part and remove unused styles in an Aspose.Cells workbook using C#
// Common Searches: how to insert a custom XML part into an Excel file with Aspose.Cells for .NET | C# code to add a custom XML part and clean up unused styles in a workbook | Aspose.Cells remove unused styles after adding custom XML parts | combine custom XML part addition and style cleanup in a single Aspose.Cells processing step | Aspose.Cells .NET remove unused styles from workbook after modifying XML parts
// Tags: custom xml part insertion Aspose.Cells | unused style removal Aspose.Cells | single-step workbook processing Aspose.Cells | c# excel custom xml and style cleanup | aspnet cells workbook optimization

using System;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Markup;

// The example loads an Excel workbook, adds a custom XML part from a UTF‑8 string, assigns a GUID as its ID, calls RemoveUnusedStyles to purge unreferenced styles, and saves the updated workbook, with comprehensive error handling.
class Program
{
    static void Main(string[] args)
    {
        // Determine input and output file paths.
        // If command‑line arguments are supplied, use them; otherwise fall back to defaults.
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        if (args.Length >= 2)
        {
            inputPath = args[0];
            outputPath = args[1];
        }

        try
        {
            // -----------------------------------------------------------------
            // 1. Load the workbook that will be processed.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook(inputPath);
            Console.WriteLine($"Loaded workbook from \"{inputPath}\".");

            // -----------------------------------------------------------------
            // 2. Add a custom XML part.
            // -----------------------------------------------------------------
            // Example XML data – in a real scenario this could be read from a file or generated dynamically.
            string xmlData = @"<MyData xmlns=""http://example.com""><Item>Sample Value</Item></MyData>";
            byte[] xmlBytes = Encoding.UTF8.GetBytes(xmlData);

            // The Add method expects the XML content and an optional schema (null if not needed).
            int partIndex = workbook.CustomXmlParts.Add(xmlBytes, null);
            CustomXmlPart customPart = workbook.CustomXmlParts[partIndex];

            // Assign a unique identifier to the part (optional but useful for later retrieval).
            customPart.ID = Guid.NewGuid().ToString();
            Console.WriteLine($"Custom XML part added. Index={partIndex}, ID={customPart.ID}");

            // -----------------------------------------------------------------
            // 3. Clean up unused styles in a single processing step.
            // -----------------------------------------------------------------
            // Aspose.Cells provides RemoveUnusedStyles to purge styles that are not referenced.
            workbook.RemoveUnusedStyles();
            Console.WriteLine("Unused styles removed from the workbook.");

            // -----------------------------------------------------------------
            // 4. Save the modified workbook.
            // -----------------------------------------------------------------
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            // Explicitly surface any failure – do not hide errors.
            Console.Error.WriteLine("An error occurred during processing:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}
