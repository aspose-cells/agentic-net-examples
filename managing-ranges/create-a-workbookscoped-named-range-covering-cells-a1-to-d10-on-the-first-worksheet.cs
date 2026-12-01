// Title: How to add a workbook‑scoped named range covering A1:D10 on the first worksheet using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# create workbook scoped named range for A1:D10 | Add a named range to the workbook collection in Aspose.Cells .NET | Set RefersTo property for a workbook‑level name with Aspose.Cells C# | Save an XLSX file that includes a custom named range using Aspose.Cells | Define absolute range address $A$1:$D$10 in Aspose.Cells C# code
// Tags: Aspose.Cells workbook‑level named range creation | C# add Name object to Worksheets collection | RefersTo assignment for Aspose.Cells Name | absolute cell range $A$1:$D$10 Aspose.Cells | export XLSX with custom named range Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The example creates a new XLSX workbook, adds a workbook‑scoped named range called 'MyRange' that references cells A1 through D10 on the first worksheet, and saves the file as NamedRangeDemo.xlsx using Aspose.Cells for .NET.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook (default format is XLSX)
            Workbook workbook = new Workbook();

            // Access the first worksheet (index 0)
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Sheet1";

            // Define the range address (absolute references)
            string rangeAddress = "$A$1:$D$10";

            // Build the RefersTo string (must start with '=')
            string refersTo = $"={sheet.Name}!{rangeAddress}";

            // Add the named range to the workbook‑scoped collection
            // Use the overload that adds only the name, then set RefersTo
            int nameIndex = workbook.Worksheets.Names.Add("MyRange");
            Name addedName = workbook.Worksheets.Names[nameIndex];
            addedName.RefersTo = refersTo;

            // Verify that the name was added
            Console.WriteLine($"Named range '{addedName.Text}' refers to: {addedName.RefersTo}");

            // Save the workbook to a file
            string outputPath = "NamedRangeDemo.xlsx";

            // Ensure the output directory exists (handle null when only a file name is provided)
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
