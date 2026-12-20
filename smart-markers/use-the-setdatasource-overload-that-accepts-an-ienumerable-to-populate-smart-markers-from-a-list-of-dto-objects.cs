// Title: How to populate Aspose.Cells smart markers from an IEnumerable<Person> list in C#
// Common Searches: Aspose.Cells bind a List<Person> to smart markers using SetDataSource | C# expand rows for each item in a collection with smart markers | Using WorkbookDesigner to process nested DTO objects in Aspose.Cells | SetDataSource overload for IEnumerable in Aspose.Cells example | populate smart markers with nested objects from a DTO collection in C#
// Tags: WorkbookDesigner SetDataSource IEnumerable | Aspose.Cells smart markers DTO collection | populate nested smart markers C# | expand rows with smart markers Aspose.Cells | bind List<Person> to smart markers

using System;
using System.Collections.Generic;
using Aspose.Cells;

namespace SmartMarkerIEnumerableDemo
{
    // Simple DTO representing a person with a nested wife object
    // The example creates a workbook, inserts smart markers that reference Person and nested Wife properties, builds a List<Person> DTO collection, binds this IEnumerable to the "Person" variable via WorkbookDesigner.SetDataSource, processes the markers to expand rows and fill data, and saves the resulting XLSX file.
    public class Person
    {
        public string Name { get; set; }
        public int Age { get; set; }
        public Wife Wife { get; set; }

        public Person(string name, int age, Wife wife)
        {
            Name = name;
            Age = age;
            Wife = wife;
        }
    }

    public class Wife
    {
        public string Name { get; set; }
        public int Age { get; set; }

        public Wife(string name, int age)
        {
            Name = name;
            Age = age;
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and obtain the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Insert smart markers into the worksheet.
                //    &=$Person.Name   -> will be replaced by each Person's Name
                //    &=$Person.Wife.Name -> will be replaced by each Person's Wife's Name
                //    The markers are placed in two rows to demonstrate iteration over the collection.
                sheet.Cells["A1"].PutValue("&=$Person.Name");
                sheet.Cells["B1"].PutValue("&=$Person.Age");
                sheet.Cells["C1"].PutValue("&=$Person.Wife.Name");
                sheet.Cells["D1"].PutValue("&=$Person.Wife.Age");

                // 3. Prepare a list of DTO objects (IEnumerable<Person>)
                List<Person> persons = new List<Person>
                {
                    new Person("Simon", 30, new Wife("Simon.Wife", 28)),
                    new Person("Johnson", 45, new Wife("Johnson.Wife", 42)),
                    new Person("Emily", 27, new Wife("Emily.Wife", 25))
                };

                // 4. Create a WorkbookDesigner, assign the workbook and bind the IEnumerable data source.
                WorkbookDesigner designer = new WorkbookDesigner
                {
                    Workbook = workbook
                };

                // The overload SetDataSource(string variable, object data) accepts any IEnumerable.
                // Here we bind the list to the variable name "Person" used in the smart markers.
                designer.SetDataSource("Person", persons);

                // 5. Process the smart markers – this expands the rows and fills data.
                designer.Process();

                // 6. Save the resulting workbook.
                string outputPath = "SmartMarkerIEnumerableOutput.xlsx";
                designer.Workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Any exception is written to the console – no failures are hidden.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
