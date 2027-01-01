// Title: How to import a list of custom objects into an Excel worksheet starting at row 2 with Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells import collection of objects beginning at second row without field‑name headers | Map class properties to Excel columns using ImportCustomObjects in Aspose.Cells | Aspose.Cells example adding a custom header row after importing objects | Save imported custom objects to an .xlsx file with Aspose.Cells .NET | AutoFitColumns after ImportCustomObjects call in C#
// Tags: ImportCustomObjects start row offset | custom object collection to Excel worksheet Aspose.Cells | skip property name header during import | add manual header row after data import | auto‑fit columns after importing data

using System;
using System.Collections.Generic;
using Aspose.Cells;

namespace ImportCustomObjectsDemo
{
    // Define a custom class whose properties will be mapped to worksheet columns
    // The sample creates a List<Person> and uses Worksheet.Cells.ImportCustomObjects to write the objects to the worksheet starting at row index 1 (the second row) and column 0 (A). ImportTableOptions disables the automatic field‑name header. A manual header row is added, columns are auto‑fitted, and the workbook is saved as CustomObjects.xlsx.
    public class Person
    {
        public string Name { get; set; }
        public int Age { get; set; }
        public string Email { get; set; }

        public Person(string name, int age, string email)
        {
            Name = name;
            Age = age;
            Email = email;
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Prepare a collection of custom objects
                List<Person> people = new List<Person>
                {
                    new Person("Alice Johnson", 30, "alice.johnson@example.com"),
                    new Person("Bob Smith", 45, "bob.smith@example.com"),
                    new Person("Carol Davis", 28, "carol.davis@example.com")
                };

                // 2. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // 3. Import the collection into the worksheet.
                //    Use ImportTableOptions to control column header inclusion.
                var importOptions = new ImportTableOptions
                {
                    // Do not import property names as column headers
                    IsFieldNameShown = false
                };
                // firstRow = 1 (zero‑based, i.e., second row), firstColumn = 0 (column A)
                worksheet.Cells.ImportCustomObjects(people, 1, 0, importOptions);

                // 4. Optionally, write a header row above the data for readability
                worksheet.Cells[0, 0].PutValue("Name");
                worksheet.Cells[0, 1].PutValue("Age");
                worksheet.Cells[0, 2].PutValue("Email");

                // 5. Auto‑fit columns to display content nicely
                worksheet.AutoFitColumns();

                // 6. Save the workbook to disk
                string outputPath = "CustomObjects.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Successfully imported {people.Count} custom objects to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while importing custom objects:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
