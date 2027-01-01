// Title: Read the subtitle text of the first chart in an ODS workbook with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# how to get chart subtitle from an ODS file | retrieve subtitle of first chart in ODS workbook using Aspose.Cells | C# code to read chart subtitle property in OpenDocument Spreadsheet | example for accessing chart.SubTitle in Aspose.Cells .NET | load ODS workbook and extract chart subtitle text with Aspose.Cells | Aspose.Cells chart subtitle returns null for ODS files C#
// Tags: open ODS spreadsheet Aspose.Cells .NET | chart subtitle extraction Aspose.Cells | first chart access ODS workbook | chart.SubTitle property C# | read OpenDocument chart subtitle

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The sample loads an ODS file into an Aspose.Cells Workbook, selects the first worksheet, checks for charts, retrieves the first Chart object, accesses its SubTitle property, and prints the subtitle text (or indicates if the subtitle is missing).
class Program
{
    static void Main(string[] args)
    {
        // Path to the ODS file. You can pass a different path as the first command‑line argument.
        string odsPath = args.Length > 0 ? args[0] : "input.ods";

        if (!System.IO.File.Exists(odsPath))
        {
            Console.WriteLine($"Error: File not found – \"{odsPath}\"");
            return;
        }

        try
        {
            // Load the ODS workbook.
            Workbook workbook = new Workbook(odsPath);

            // Get the first worksheet (index 0).
            Worksheet worksheet = workbook.Worksheets[0];

            // Verify that the worksheet contains at least one chart.
            if (worksheet.Charts.Count == 0)
            {
                Console.WriteLine("The workbook does not contain any charts.");
                return;
            }

            // Retrieve the first chart.
            Chart chart = worksheet.Charts[0];

            // Access the subtitle (only applicable for ODS files).
            Title subtitle = chart.SubTitle;

            if (subtitle == null)
            {
                Console.WriteLine("The chart does not have a subtitle object.");
            }
            else
            {
                // The subtitle text may be empty if it was never set.
                string subtitleText = subtitle.Text ?? string.Empty;
                Console.WriteLine($"Chart subtitle: \"{subtitleText}\"");
            }
        }
        catch (Exception ex)
        {
            // Output any unexpected errors.
            Console.WriteLine($"An exception occurred: {ex.Message}");
        }
    }
}
