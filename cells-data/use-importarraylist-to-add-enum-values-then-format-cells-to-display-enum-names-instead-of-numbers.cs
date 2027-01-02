using System;
using System.Collections;
using Aspose.Cells;

namespace ImportEnumExample
{
    // Define an example enum
    enum WeekDay
    {
        Sunday = 0,
        Monday = 1,
        Tuesday = 2,
        Wednesday = 3,
        Thursday = 4,
        Friday = 5,
        Saturday = 6
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Prepare an ArrayList containing enum values
                ArrayList enumValues = new ArrayList
                {
                    WeekDay.Monday,    // 1
                    WeekDay.Wednesday, // 3
                    WeekDay.Friday     // 5
                };

                // 3. Import the ArrayList into the worksheet starting at cell A1 (vertical import)
                // ImportArrayList writes the numeric underlying values of the enum
                sheet.Cells.ImportArrayList(enumValues, 0, 0, true); // row 0, column 0 => A1, vertical = true

                // 4. Create a custom number format that maps the numeric values to enum names
                // The format uses conditional sections: [=value]"text";
                string customNumberFormat =
                    "[=0]\"Sunday\";" +
                    "[=1]\"Monday\";" +
                    "[=2]\"Tuesday\";" +
                    "[=3]\"Wednesday\";" +
                    "[=4]\"Thursday\";" +
                    "[=5]\"Friday\";" +
                    "[=6]\"Saturday\";";

                // 5. Apply the custom format to the imported range (A1:A3)
                Style enumStyle = workbook.CreateStyle();
                enumStyle.Custom = customNumberFormat;

                StyleFlag flag = new StyleFlag();
                flag.NumberFormat = true; // enable custom number format

                // Apply the style to the exact range where data was imported
                Aspose.Cells.Range importedRange = sheet.Cells.CreateRange("A1:A3");
                importedRange.ApplyStyle(enumStyle, flag);

                // 6. Save the workbook
                string outputPath = "EnumDisplay.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Numeric enum values are stored, but cells display the enum names via custom formatting.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}