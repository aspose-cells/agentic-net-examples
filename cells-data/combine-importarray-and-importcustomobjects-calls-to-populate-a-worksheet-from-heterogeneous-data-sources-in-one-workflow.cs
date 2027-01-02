using System;
using System.Collections.Generic;
using Aspose.Cells;

namespace AsposeCellsImportDemo
{
    // Simple POCO class to demonstrate ImportCustomObjects
    public class Person
    {
        public string Name { get; set; }
        public int Age { get; set; }
        public string City { get; set; }

        public Person(string name, int age, string city)
        {
            Name = name;
            Age = age;
            City = city;
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // -----------------------------------------------------------------
                // 2. Prepare a 2‑dimensional array (heterogeneous data source)
                // -----------------------------------------------------------------
                // This array will be placed at the top of the sheet.
                string[,] headerArray = new string[2, 3]
                {
                    { "Header 1", "Header 2", "Header 3" },
                    { "SubHeader A", "SubHeader B", "SubHeader C" }
                };

                // Import the array starting at cell A1 (row 0, column 0)
                cells.ImportArray(headerArray, 0, 0);
                Console.WriteLine("Array imported successfully.");

                // -----------------------------------------------------------------
                // 3. Prepare a list of custom objects (second heterogeneous source)
                // -----------------------------------------------------------------
                List<Person> people = new List<Person>
                {
                    new Person("John Doe", 30, "New York"),
                    new Person("Jane Smith", 25, "London"),
                    new Person("Sam Brown", 40, "Sydney")
                };

                // Convert the list to an object array as required by ImportCustomObjects
                object[] customObjects = people.ToArray();

                // Define import options – we want the property names as column headers.
                ImportTableOptions importOptions = new ImportTableOptions
                {
                    IsFieldNameShown = true   // Show property names as the first row
                };

                // Determine the start row for custom objects.
                // The array occupied rows 0 and 1, so start at row 2 (zero‑based index).
                int startRowForObjects = headerArray.GetLength(0);
                int startColumnForObjects = 0;

                // Perform the import
                int rowsImported = cells.ImportCustomObjects(customObjects, startRowForObjects, startColumnForObjects, importOptions);
                Console.WriteLine($"{rowsImported} custom object rows imported successfully.");

                // -----------------------------------------------------------------
                // 4. Auto‑fit columns for better visibility
                // -----------------------------------------------------------------
                worksheet.AutoFitColumns();

                // -----------------------------------------------------------------
                // 5. Save the workbook
                // -----------------------------------------------------------------
                string outputPath = "CombinedImportDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the import workflow:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}