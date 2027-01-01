// Title: Setting the built‑in Title document property of an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells example for setting the workbook Title built‑in property | How to add a custom Title metadata to an XLSX file using Aspose.Cells .NET | Set Excel document Title property programmatically with Aspose.Cells in C# | Aspose.Cells built‑in document properties tutorial for .NET developers | Saving an Excel workbook with Title metadata using Aspose.Cells C#
// Tags: Aspose.Cells set workbook title property | C# built-in document properties Excel | Aspose.Cells BuiltInDocumentProperties API | save Excel workbook with metadata .NET | Excel file Title metadata Aspose.Cells

using System;
using Aspose.Cells;

namespace AsposeCellsTitlePropertyDemo
{
    // This C# example creates a new Excel workbook, assigns a descriptive string to the built‑in Title property via the BuiltInDocumentProperties collection, adds sample data, and saves the file as ProjectWorkbook.xlsx while handling potential exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Define the output file name
            const string outputFile = "ProjectWorkbook.xlsx";

            try
            {
                // Create a new workbook instance
                using (Workbook workbook = new Workbook())
                {
                    // Set a descriptive title for the workbook using the built‑in document properties
                    // The BuiltInDocumentProperties collection can be accessed by property name.
                    // Title is a standard built‑in property.
                    workbook.BuiltInDocumentProperties["Title"].Value = "My Awesome Project – Financial Report";

                    // (Optional) Add some sample data to demonstrate that the workbook is functional
                    Worksheet sheet = workbook.Worksheets[0];
                    sheet.Name = "Summary";
                    sheet.Cells["A1"].PutValue("Report generated on:");
                    sheet.Cells["B1"].PutValue(DateTime.Now);
                    sheet.Cells["A2"].PutValue("Prepared by:");
                    sheet.Cells["B2"].PutValue(Environment.UserName);

                    // Save the workbook to the specified file in XLSX format
                    workbook.Save(outputFile, SaveFormat.Xlsx);
                }

                Console.WriteLine($"Workbook created successfully and saved as \"{outputFile}\".");
                Console.WriteLine("Title property set to: My Awesome Project – Financial Report");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during workbook creation or saving
                Console.Error.WriteLine("An error occurred while creating the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
