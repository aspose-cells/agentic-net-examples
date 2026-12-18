// Title: Sorting a C# List by a property before using Aspose.Cells Smart Markers to generate ordered rows
// Common Searches: C# sort list of objects by age before Aspose.Cells WorkbookDesigner smart markers | Aspose.Cells smart markers preserve row order after sorting data source in .NET | How to apply List.Sort with custom comparer for smart marker merging in Aspose.Cells | Generate Excel with Aspose.Cells smart markers from a sorted collection in C# | C# example of ordering data for smart marker row expansion in Aspose.Cells
// Tags: c# list sorting for aspose.cells smart markers | aspose.cells workbookdesigner setdatasource sorted collection | smart markers row order based on collection sort | excel generation with aspose.cells sorted data source | custom comparer list.sort for aspose.cells template

using System;
using System.Collections.Generic;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace SmartMarkersSortingDemo
{
    // Simple POCO representing the data to be merged via Smart Markers
    // The sample creates a List<Person>, sorts it by the Age property, builds an in‑memory workbook with a header and a smart‑marker row (&=People.Name, &=People.Age), assigns the sorted list to WorkbookDesigner via SetDataSource("People", people), processes the markers so rows are expanded in the sorted order, and saves the result as SmartMarkersSortedOutput.xlsx.
    public class Person
    {
        public string Name { get; set; }
        public int Age { get; set; }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Prepare unsorted data
                List<Person> people = new List<Person>
                {
                    new Person { Name = "Alice", Age = 34 },
                    new Person { Name = "Bob",   Age = 28 },
                    new Person { Name = "Carol", Age = 45 },
                    new Person { Name = "Dave",  Age = 22 }
                };

                // 2. Sort the collection by Age (ascending) before merging
                people.Sort((p1, p2) => p1.Age.CompareTo(p2.Age));

                // 3. Create a template workbook in memory and place Smart Markers
                Workbook templateWorkbook = new Workbook();
                Worksheet sheet = templateWorkbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Header row (optional, not a smart marker)
                cells["A1"].PutValue("Name");
                cells["B1"].PutValue("Age");

                // Smart marker row – the marker syntax tells Aspose.Cells to repeat this row for each item in the collection
                cells["A2"].PutValue("&=People.Name");
                cells["B2"].PutValue("&=People.Age");

                // 4. Initialize WorkbookDesigner with the template workbook
                WorkbookDesigner designer = new WorkbookDesigner
                {
                    Workbook = templateWorkbook
                };

                // 5. Set the sorted data source. The name "People" must match the collection name used in the markers.
                designer.SetDataSource("People", people);

                // 6. Process the smart markers – this will expand the template row and fill data in sorted order
                designer.Process();

                // 7. Save the resulting workbook
                string outputPath = "SmartMarkersSortedOutput.xlsx";
                designer.Workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Smart markers processed successfully. Output saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing smart markers:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
