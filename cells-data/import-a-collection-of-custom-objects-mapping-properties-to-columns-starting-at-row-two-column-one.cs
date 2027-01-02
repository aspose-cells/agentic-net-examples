using System;
using System.Collections.Generic;
using Aspose.Cells;

namespace ImportCustomObjectsDemo
{
    // Define a custom class whose instances will be imported.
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
                // 1. Prepare a collection of custom objects.
                List<Person> people = new List<Person>
                {
                    new Person("Alice Johnson", 30, "alice.johnson@example.com"),
                    new Person("Bob Smith", 45, "bob.smith@example.com"),
                    new Person("Carol Davis", 27, "carol.davis@example.com")
                };

                // 2. Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // 3. Set import options – include column names as header.
                ImportTableOptions importOptions = new ImportTableOptions
                {
                    IsFieldNameShown = true // adds a header row with property names
                };

                // 4. Import the collection into the worksheet starting at row 2 (index 1) and column A (index 0).
                worksheet.Cells.ImportCustomObjects(people, 1, 0, importOptions);

                // 5. Adjust column widths for better readability.
                worksheet.AutoFitColumns();

                // 6. Save the workbook to a file.
                string outputPath = "ImportedPeople.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Successfully imported {people.Count} objects to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during import:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}