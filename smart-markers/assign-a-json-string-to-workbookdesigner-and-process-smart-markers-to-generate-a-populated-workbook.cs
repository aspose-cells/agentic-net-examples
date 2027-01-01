// Title: How to assign a JSON string to WorkbookDesigner and process smart markers to fill an Excel template with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set JSON data source for WorkbookDesigner smart markers | populate Excel template using smart markers from a JSON string in .NET | process smart markers with WorkbookDesigner to generate an XLSX file from an in‑memory workbook | example of using WorkbookDesigner.SetJsonDataSource in C# | replace smart markers with JSON values in an Aspose.Cells workbook
// Tags: WorkbookDesigner SetJsonDataSource JSON | Aspose.Cells smart markers JSON | populate Excel template with smart markers | process smart markers to generate XLSX | C# in-memory workbook template

using System;
using Aspose.Cells;

namespace SmartMarkerJsonExample
{
    // The example creates an in‑memory workbook, inserts smart markers that reference a JSON variable (e.g., &=ds.person.name), assigns a JSON string as the data source to a WorkbookDesigner using SetJsonDataSource, processes the markers to replace them with actual values, and saves the populated workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook (template) in memory.
                Workbook templateWorkbook = new Workbook();

                // 2. Access the first worksheet.
                Worksheet sheet = templateWorkbook.Worksheets[0];

                // 3. Insert a smart marker that will be replaced by JSON data.
                // The syntax "&=ds.person.name" tells the designer to look for a variable named "ds"
                // and then navigate to the "person" object and its "name" property.
                sheet.Cells["A1"].PutValue("&=ds.person.name");
                sheet.Cells["A2"].PutValue("&=ds.person.age");

                // 4. Prepare a JSON string that matches the smart marker paths.
                // This JSON represents an object with a "person" sub‑object.
                string jsonData = @"{
                    ""person"": {
                        ""name"": ""John Doe"",
                        ""age"": 30
                    }
                }";

                // 5. Create a WorkbookDesigner and assign the template workbook.
                WorkbookDesigner designer = new WorkbookDesigner();
                designer.Workbook = templateWorkbook;

                // 6. Set the JSON string as a data source named "ds".
                // The first parameter is the variable name used in the smart markers.
                designer.SetJsonDataSource("ds", jsonData);

                // 7. Process the smart markers. This will replace the markers with actual data.
                designer.Process();

                // 8. Save the populated workbook to a file.
                string outputPath = "OutputSmartMarker.xlsx";
                designer.Workbook.Save(outputPath, SaveFormat.Xlsx);

                // 9. Verify that the values were populated.
                Console.WriteLine("Smart marker processing completed.");
                Console.WriteLine($"A1 (Name)  : {sheet.Cells["A1"].StringValue}");
                Console.WriteLine($"A2 (Age)   : {sheet.Cells["A2"].StringValue}");
                Console.WriteLine($"Workbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
