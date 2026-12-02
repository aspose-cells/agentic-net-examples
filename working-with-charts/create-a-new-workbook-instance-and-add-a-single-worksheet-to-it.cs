// Title: Create an empty workbook and add a named worksheet with Aspose.Cells for .NET (C#)
// Common Searches: how to create a workbook without default sheets using Aspose.Cells C# | add a custom worksheet named MySheet to a new Aspose.Cells workbook | remove all worksheets from a newly created Aspose.Cells workbook in C# | save a single‑sheet workbook as XLSX with Aspose.Cells .NET | write a value to cell A1 in an Aspose.Cells workbook using C#
// Tags: empty workbook initialization Aspose.Cells .NET | default worksheet removal Aspose.Cells | named worksheet addition Aspose.Cells C# | XLSX file saving Aspose.Cells | cell A1 value insertion Aspose.Cells C#

using System;
using Aspose.Cells;

namespace AsposeCellsAddWorksheet
{
    // The example creates a new Aspose.Cells Workbook, removes the automatically added default worksheet, adds a single worksheet named "MySheet", writes a test string to cell A1, saves the file as SingleWorksheet.xlsx, and outputs the workbook path, sheet count, and sheet name, all with proper exception handling.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new empty workbook instance
                Workbook workbook = new Workbook();

                // Remove any default worksheets (a new workbook contains one by default)
                while (workbook.Worksheets.Count > 0)
                {
                    workbook.Worksheets.RemoveAt(0);
                }

                // Add a single worksheet named "MySheet"
                workbook.Worksheets.Add("MySheet");
                Worksheet sheet = workbook.Worksheets[0]; // the newly added sheet

                // Write a test value to verify the worksheet is functional
                sheet.Cells["A1"].PutValue("Worksheet added successfully.");

                // Save the workbook to a file in the current directory
                string outputPath = "SingleWorksheet.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved to '{outputPath}'.");
                Console.WriteLine($"Worksheet count: {workbook.Worksheets.Count}");
                Console.WriteLine($"First worksheet name: {sheet.Name}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while creating the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
