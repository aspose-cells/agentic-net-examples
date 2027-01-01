// Title: Use Aspose.Cells WorkbookDesigner to auto‑populate excess rows into new worksheets for XLS (97‑2003) files in C#
// Common Searches: c# Aspose.Cells auto populate data to a new sheet when Excel 97-2003 row limit is reached | how to split a large collection across multiple worksheets using WorkbookDesigner smart markers | Aspose.Cells smart markers overflow rows into additional worksheets example | populate 70,000 rows into an XLS file with Aspose.Cells C# WorkbookDesigner | automatic worksheet creation on row limit exceed using Aspose.Cells
// Tags: WorkbookDesigner auto‑populate across worksheets | smart markers row overflow handling | Excel 97‑2003 row limit workaround Aspose.Cells | C# generate multiple worksheets from large collection | Aspose.Cells save as XLS with automatic sheet splitting

using System;
using System.Collections.Generic;
using Aspose.Cells;

namespace AutoPopulateDemo
{
    // Simple POCO class representing a data row
    // The example creates an in‑memory workbook with smart markers for a Person collection, binds 70,000 Person objects, and calls WorkbookDesigner.Process() to automatically generate new worksheets when the 65,535‑row limit of the XLS (Excel 97‑2003) format is reached. The workbook is saved as an XLS file and the program reports the number of worksheets created and the row count in each.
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
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook that contains smart markers for the data.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook(); // In‑memory workbook
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "PrimaryData";

                // Header row
                sheet.Cells["A1"].PutValue("Name");
                sheet.Cells["B1"].PutValue("Age");

                // Smart marker rows – the designer will repeat this row for each item
                sheet.Cells["A2"].PutValue("&=Person.Name");
                sheet.Cells["B2"].PutValue("&=Person.Age");

                // -----------------------------------------------------------------
                // 2. Build a data source that exceeds the row limit of the target format.
                //    For XLS (Excel 97‑2003) the limit is 65,535 rows. We'll create 70,000 rows.
                // -----------------------------------------------------------------
                const int totalRows = 70000;
                List<Person> persons = new List<Person>(totalRows);
                for (int i = 1; i <= totalRows; i++)
                {
                    persons.Add(new Person($"Person_{i}", i % 100));
                }

                // -----------------------------------------------------------------
                // 3. Configure WorkbookDesigner.
                //    Auto‑populate will automatically create new worksheets when the
                //    current sheet reaches its row limit.
                // -----------------------------------------------------------------
                WorkbookDesigner designer = new WorkbookDesigner(workbook);
                designer.SetDataSource("Person", persons); // Bind the collection to the marker name

                // Process the smart markers – this will populate the primary sheet and,
                // when the row limit is hit, automatically create a new sheet and continue.
                designer.Process();

                // -----------------------------------------------------------------
                // 4. Save the result as an XLS file (so the 65,535 row limit applies).
                // -----------------------------------------------------------------
                string outputPath = "AutoPopulateDemo.xls";
                workbook.Save(outputPath, SaveFormat.Excel97To2003);
                Console.WriteLine($"Workbook saved to {outputPath}");

                // -----------------------------------------------------------------
                // 5. Report how many worksheets were created and the row count of each.
                // -----------------------------------------------------------------
                Console.WriteLine($"Total worksheets created: {workbook.Worksheets.Count}");
                for (int i = 0; i < workbook.Worksheets.Count; i++)
                {
                    Worksheet ws = workbook.Worksheets[i];
                    // MaxDataRow is zero‑based; add 1 for human‑readable count.
                    int populatedRows = ws.Cells.MaxDataRow + 1;
                    Console.WriteLine($"Worksheet \"{ws.Name}\" contains {populatedRows} rows of data.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
            finally
            {
                // Keep console window open when run from IDE
                Console.WriteLine("Press any key to exit...");
                Console.ReadKey();
            }
        }
    }
}
