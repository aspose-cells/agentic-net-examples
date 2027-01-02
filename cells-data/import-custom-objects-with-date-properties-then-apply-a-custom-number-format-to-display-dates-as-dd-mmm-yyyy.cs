using System;
using System.Collections.Generic;
using Aspose.Cells;

namespace AsposeCellsDateImportDemo
{
    // Custom object with a DateTime property and an additional sample property
    public class Record
    {
        public string Name { get; set; }
        public DateTime EventDate { get; set; }

        public Record(string name, DateTime eventDate)
        {
            Name = name;
            EventDate = eventDate;
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Prepare a list of custom objects
                List<Record> records = new List<Record>
                {
                    new Record("Alpha",   new DateTime(2023, 1, 15)),
                    new Record("Beta",    new DateTime(2023, 2, 28)),
                    new Record("Gamma",   new DateTime(2023, 3, 10)),
                    new Record("Delta",   new DateTime(2023, 4, 5)),
                    new Record("Epsilon", new DateTime(2023, 5, 20))
                };

                // 2. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 3. Import the custom objects into the worksheet.
                //    Use ImportTableOptions to indicate that field names (property names) should be written as headers.
                ImportTableOptions importOptions = new ImportTableOptions
                {
                    IsFieldNameShown = true   // Write property names as the first row
                };
                // Parameters: objects, startRow, startColumn, options
                sheet.Cells.ImportCustomObjects(records, 0, 0, importOptions);

                // 4. Apply a custom number format to the column that holds the dates.
                //    In this example, the date column is the second column (index 1) because
                //    the first property (Name) occupies column A.
                Style dateStyle = workbook.CreateStyle();
                dateStyle.Custom = "dd-MMM-yyyy"; // Desired display format

                StyleFlag styleFlag = new StyleFlag
                {
                    NumberFormat = true   // Apply only the number format part of the style
                };

                // Apply the style to the entire column (including the header for consistency)
                sheet.Cells.Columns[1].ApplyStyle(dateStyle, styleFlag);

                // 5. Save the workbook to a file
                string outputPath = "CustomObjectsWithFormattedDates.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Any unexpected errors are written to the console.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}