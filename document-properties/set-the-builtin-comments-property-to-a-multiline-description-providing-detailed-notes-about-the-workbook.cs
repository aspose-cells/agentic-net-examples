// Title: How to set a multiline built‑in Comments document property in an Excel workbook using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set workbook Comments property with line breaks | add detailed multiline notes to Excel built‑in Comments using Aspose.Cells | C# example for writing multiline text to the Comments document property in an XLSX file | save Excel file with multiline Comments property via Aspose.Cells .NET API | populate built‑in Comments property with author and timestamp in Aspose.Cells workbook
// Tags: set built-in comments property Aspose.Cells | multiline Excel document property C# | add workbook notes Aspose.Cells | save workbook with comments property Xlsx | Aspose.Cells built-in document properties example

using System;
using System.IO;
using Aspose.Cells;

// The sample creates a new Workbook, inserts sample data, builds a multiline string containing author, date, and notes, assigns it to the built‑in Comments property (or adds it as a custom property if missing), and saves the file as WorkbookWithComments.xlsx while printing the path and the set Comments value.
class Program
{
    static void Main(string[] args)
    {
        try
        {
            // Initialize a new workbook (default format is XLSX)
            Workbook workbook = new Workbook();

            // Access the first worksheet (optional, just to have some content)
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "DataSheet";
            sheet.Cells["A1"].PutValue("Sample Data");
            sheet.Cells["B1"].PutValue(12345);

            // Prepare a multiline description for the built‑in Comments property
            string multilineComments = 
                "This workbook was generated programmatically using Aspose.Cells for .NET.\n" +
                "It contains sample data for demonstration purposes.\n" +
                "Author: Automated Script\n" +
                "Created on: " + DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + "\n" +
                "Notes:\n" +
                "  • Column A holds textual identifiers.\n" +
                "  • Column B holds numeric values.\n" +
                "  • Feel free to modify or extend as needed.";

            // Set the built‑in Comments property (part of BuiltInDocumentProperties)
            // The property name is case‑sensitive as defined in the Excel specification.
            if (workbook.BuiltInDocumentProperties["Comments"] != null)
            {
                workbook.BuiltInDocumentProperties["Comments"].Value = multilineComments;
            }
            else
            {
                // If the property does not exist (unlikely), add it as a custom property.
                workbook.CustomDocumentProperties.Add("Comments", multilineComments);
            }

            // Save the workbook to a file
            string outputPath = Path.Combine(Directory.GetCurrentDirectory(), "WorkbookWithComments.xlsx");
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine("Workbook created successfully.");
            Console.WriteLine("File saved to: " + outputPath);
            Console.WriteLine("Built‑in Comments property set to:");
            Console.WriteLine(multilineComments);
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while creating the workbook:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}
