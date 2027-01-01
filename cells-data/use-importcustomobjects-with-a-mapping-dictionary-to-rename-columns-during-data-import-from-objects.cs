// Title: Import a list of C# objects into Excel with custom column headers using Aspose.Cells ImportCustomObjects
// Common Searches: C# Aspose.Cells import list of objects with custom column names | Rename Excel headers after using ImportCustomObjects in Aspose.Cells | Map object properties to different Excel column titles using Aspose.Cells C# | ImportCustomObjects overload example for custom headers in C# | Set custom column headers when importing custom objects to a worksheet with Aspose.Cells
// Tags: ImportCustomObjects custom header mapping | Aspose.Cells import object list C# | Excel column renaming after data import | C# workbook save with custom column titles | Aspose.Cells property order import

using System;
using System.Collections.Generic;
using Aspose.Cells;

namespace ImportCustomObjectsDemo
{
    // Sample data class
    // The example creates a workbook, defines a Person class, and uses the ImportCustomObjects overload to import a List<Person> into the first worksheet. After import, it replaces the default column names with custom headers "Name" and "Years", auto‑fits the columns, and saves the file as ImportCustomObjectsWithMapping.xlsx.
    public class Person
    {
        public string FirstName { get; set; }
        public int Age { get; set; }

        public Person(string firstName, int age)
        {
            FirstName = firstName;
            Age = age;
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // 2. Prepare a collection of custom objects
                List<Person> people = new List<Person>
                {
                    new Person("John", 30),
                    new Person("Alice", 25),
                    new Person("Bob", 40)
                };

                // 3. Define property order and import options
                //    Property names correspond to Person's properties
                string[] propertyNames = new[] { "FirstName", "Age" };
                bool includeColumnNames = false;   // we'll set custom headers manually
                int startRow = 0;
                int startColumn = 0;
                int importRows = people.Count;     // number of rows to import
                bool insertRows = true;            // insert rows for the data
                string dateFormatString = "";      // not used for this data
                bool isVertical = false;           // each object occupies a row

                // 4. Import the custom objects into the worksheet using the correct overload
                int importedRows = worksheet.Cells.ImportCustomObjects(
                    people,
                    propertyNames,
                    includeColumnNames,
                    startRow,
                    startColumn,
                    importRows,
                    insertRows,
                    dateFormatString,
                    isVertical);

                // 5. Rename the header columns according to the desired mapping
                worksheet.Cells[0, 0].PutValue("Name");
                worksheet.Cells[0, 1].PutValue("Years");

                Console.WriteLine($"Successfully imported {importedRows} rows (including header).");

                // 6. Auto‑fit the columns for better appearance
                worksheet.AutoFitColumns();

                // 7. Save the workbook to disk
                string outputPath = "ImportCustomObjectsWithMapping.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the import process:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
