using System;
using System.IO;
using Aspose.Cells;

namespace RemoveNamedRangeDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate some sample data
                worksheet.Cells["A1"].PutValue(10);
                worksheet.Cells["B1"].PutValue(20);
                worksheet.Cells["A2"].PutValue(30);
                worksheet.Cells["B2"].PutValue(40);

                // Add a named range called "SummaryData" that refers to the sample data.
                // In older API versions Add takes only the name; RefersTo is set separately.
                string sheetName = worksheet.Name; // typically "Sheet1"
                NameCollection names = workbook.Worksheets.Names;
                int nameIndex = names.Add("SummaryData");
                names[nameIndex].RefersTo = $"{sheetName}!A1:B2";

                // Display all named ranges before removal
                Console.WriteLine("Named ranges before removal:");
                foreach (Name name in names)
                {
                    Console.WriteLine($"  Name: {name.Text}, RefersTo: {name.RefersTo}");
                }

                // Find the index of the named range (if it exists)
                int indexToRemove = -1;
                for (int i = 0; i < names.Count; i++)
                {
                    if (string.Equals(names[i].Text, "SummaryData", StringComparison.OrdinalIgnoreCase))
                    {
                        indexToRemove = i;
                        break;
                    }
                }

                // Remove the named range if found
                if (indexToRemove >= 0)
                {
                    names.RemoveAt(indexToRemove);
                    Console.WriteLine($"Removed \"SummaryData\" using RemoveAt({indexToRemove}).");
                }
                else
                {
                    Console.WriteLine("Named range \"SummaryData\" was not found.");
                }

                // Verify that the named range no longer exists
                bool stillExists = false;
                foreach (Name name in names)
                {
                    if (string.Equals(name.Text, "SummaryData", StringComparison.OrdinalIgnoreCase))
                    {
                        stillExists = true;
                        break;
                    }
                }

                Console.WriteLine($"Verification result: \"SummaryData\" {(stillExists ? "is still present" : "has been removed")}.");

                // Display all named ranges after removal for confirmation
                Console.WriteLine("Named ranges after removal:");
                foreach (Name name in names)
                {
                    Console.WriteLine($"  Name: {name.Text}, RefersTo: {name.RefersTo}");
                }

                // Save the workbook to disk (optional, demonstrates that the file is still valid)
                string outputPath = "Workbook_AfterRemoval.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }
    }
}