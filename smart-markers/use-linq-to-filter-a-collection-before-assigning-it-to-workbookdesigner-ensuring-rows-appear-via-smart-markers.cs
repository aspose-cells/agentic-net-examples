// Title: Use LINQ to filter a list and populate Aspose.Cells WorkbookDesigner smart markers in C#
// Common Searches: C# LINQ filter list before assigning to WorkbookDesigner smart markers Aspose.Cells | How to bind a filtered collection to smart markers using Aspose.Cells WorkbookDesigner | Aspose.Cells smart marker row expansion with LINQ filtered data source | Example of using LINQ Where clause with Aspose.Cells WorkbookDesigner in .NET | Generate rows from filtered collection using smart markers in Aspose.Cells
// Tags: LINQ filtered collection with WorkbookDesigner | Aspose.Cells smart markers data source filtering | C# smart marker row expansion using LINQ | WorkbookDesigner SetDataSource filtered list | Aspose.Cells export filtered data to XLSX

using System;
using System.Collections.Generic;
using System.Linq;
using Aspose.Cells;

namespace AsposeCellsSmartMarkerLinqDemo
{
    // The example creates a List<Person>, applies a LINQ Where clause to keep only records where Age > 25, builds a workbook with smart markers for Name and Age, assigns the filtered list to the WorkbookDesigner as the "Person" data source, processes the smart markers to expand rows, and saves the resulting XLSX file.
    public class Person
    {
        public string Name { get; set; }
        public int Age { get; set; }

        public Person(string name, int age)
        {
            Name = name;
            Age = age;
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // ------------------------------------------------------------
            // 1. Prepare sample data
            // ------------------------------------------------------------
            List<Person> people = new List<Person>
            {
                new Person("John", 22),
                new Person("Alice", 27),
                new Person("Bob", 31),
                new Person("Eve", 24)
            };

            // ------------------------------------------------------------
            // 2. Filter the collection with LINQ (only Age > 25)
            // ------------------------------------------------------------
            List<Person> filteredPeople = people.Where(p => p.Age > 25).ToList();

            // ------------------------------------------------------------
            // 3. Build a workbook that contains smart markers
            // ------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Header row
            sheet.Cells["A1"].PutValue("Name");
            sheet.Cells["B1"].PutValue("Age");

            // Smart markers – they will be expanded into rows after processing
            sheet.Cells["A2"].PutValue("&Person.Name");
            sheet.Cells["B2"].PutValue("&Person.Age");

            // ------------------------------------------------------------
            // 4. Assign the filtered collection to WorkbookDesigner
            // ------------------------------------------------------------
            WorkbookDesigner designer = new WorkbookDesigner(workbook);
            designer.SetDataSource("Person", filteredPeople);

            // ------------------------------------------------------------
            // 5. Process smart markers and save the result
            // ------------------------------------------------------------
            designer.Process();

            string outputPath = "SmartMarkerLinqResult.xlsx";
            designer.Workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved to: {outputPath}");
            Console.WriteLine($"Number of rows generated (filtered collection count): {filteredPeople.Count}");
        }
    }
}
