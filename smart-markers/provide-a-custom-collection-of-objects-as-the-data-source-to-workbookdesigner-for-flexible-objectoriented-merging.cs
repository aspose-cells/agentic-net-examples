// Title: Binding a custom List<Level> POCO collection to WorkbookDesigner smart markers in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# bind List of objects to WorkbookDesigner smart markers | How to expand rows using &Collection.Property syntax with WorkbookDesigner | SetDataSource with custom POCO collection in Aspose.Cells .NET example | Generate Excel file from in‑memory template using smart markers and a List in C# | WorkbookDesigner process smart markers for collection data source
// Tags: WorkbookDesigner SetDataSource with generic list | Aspose.Cells smart markers collection binding | C# expand rows using &Collection.Property syntax | Excel template generation using POCO collection | Aspose.Cells .NET custom data source for workbook designer

using System;
using System.Collections.Generic;
using Aspose.Cells;

namespace WorkbookDesignerCustomCollectionDemo
{
    // Simple POCO that will be used as a data source item
    // The example creates an in‑memory Excel workbook, adds smart markers that reference a custom POCO collection named Level, builds a List<Level> with sample data, binds this list to WorkbookDesigner via SetDataSource, processes the markers to repeat rows for each collection item, and saves the populated workbook as an XLSX file.
    public class Level
    {
        public string Name { get; set; }
        public string Value { get; set; }

        public Level(string name, string value)
        {
            Name = name;
            Value = value;
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook (in‑memory template)
                Workbook templateWorkbook = new Workbook();
                Worksheet sheet = templateWorkbook.Worksheets[0];
                sheet.Name = "Demo";

                // 2. Insert smart markers that reference the custom collection.
                //    The marker syntax "&CollectionName.PropertyName" tells WorkbookDesigner
                //    to repeat the row for each item in the collection.
                sheet.Cells["A1"].PutValue("Level Name");
                sheet.Cells["B1"].PutValue("Level Value");
                sheet.Cells["A2"].PutValue("&Level.Name");
                sheet.Cells["B2"].PutValue("&Level.Value");

                // 3. Build a custom collection of Level objects.
                List<Level> levels = new List<Level>
                {
                    new Level("Alpha",   "100"),
                    new Level("Beta",    "200"),
                    new Level("Gamma",   "300"),
                    new Level("Delta",   "400")
                };

                // 4. Create a WorkbookDesigner and bind the template workbook.
                WorkbookDesigner designer = new WorkbookDesigner
                {
                    Workbook = templateWorkbook
                };

                // 5. Set the custom collection as a data source.
                //    The first argument is the name used in the smart markers ("Level").
                designer.SetDataSource("Level", levels);

                // 6. Process the smart markers. The overload without parameters
                //    automatically expands the markers based on the collection.
                designer.Process();

                // 7. Save the result to disk.
                const string outputPath = "CustomCollection_Output.xlsx";
                designer.Workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook successfully generated: {outputPath}");
            }
            catch (Exception ex)
            {
                // Any unexpected error will be reported here.
                Console.Error.WriteLine("An error occurred while generating the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
