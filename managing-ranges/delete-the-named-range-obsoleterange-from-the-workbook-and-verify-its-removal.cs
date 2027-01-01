// Title: Delete a specific named range from an Excel workbook and confirm its removal using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# remove a named range from a workbook | how to check if a named range still exists after deletion with Aspose.Cells | C# code to delete the named range ObsoleteRange in an Excel file | verify named range removal using Aspose.Cells NameCollection | list named ranges before and after deletion with Aspose.Cells .NET
// Tags: Aspose.Cells NameCollection.Remove usage | delete Excel named range C# | verify named range existence Aspose.Cells | manage named ranges Aspose.Cells .NET | remove specific named range from workbook

using System;
using System.IO;
using Aspose.Cells;

// The example loads or creates a workbook, adds a named range "ObsoleteRange" if needed, removes it with NameCollection.Remove, checks that the range no longer exists, lists named ranges before and after deletion, and saves the result to an XLSX file.
class Program
{
    static void Main()
    {
        const string inputPath = "Sample.xlsx";
        const string outputPath = "Result.xlsx";

        Workbook workbook;

        // Load existing workbook if the file exists; otherwise create a new one
        try
        {
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            else
            {
                workbook = new Workbook();
                Console.WriteLine("Input file not found. Created a new workbook.");
            }
        }
        catch (Exception ex)
        {
            // Fallback to a new workbook on any unexpected error
            workbook = new Workbook();
            Console.WriteLine($"Error loading workbook: {ex.Message}. Created a new workbook.");
        }

        // Ensure there is at least one worksheet
        Worksheet sheet = workbook.Worksheets[0];
        sheet.Name = "DataSheet";

        // Populate some cells (optional, just to have a range to name)
        sheet.Cells["A1"].PutValue(10);
        sheet.Cells["B1"].PutValue(20);
        sheet.Cells["A2"].PutValue(30);
        sheet.Cells["B2"].PutValue(40);

        // Work with named ranges via the worksheet collection's Names collection
        NameCollection names = workbook.Worksheets.Names;
        const string namedRange = "ObsoleteRange";
        string rangeRef = $"{sheet.Name}!A1:B2";

        // Add the named range if it does not already exist
        try
        {
            if (names[namedRange] == null)
            {
                // Add the name first, then set its reference
                int index = names.Add(namedRange);
                Name name = names[index];
                name.RefersTo = rangeRef;
                Console.WriteLine($"Added named range \"{namedRange}\" referring to \"{rangeRef}\".");
            }
            else
            {
                Console.WriteLine($"Named range \"{namedRange}\" already exists.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error adding named range \"{namedRange}\": {ex.Message}");
        }

        // List all named ranges before deletion
        Console.WriteLine("\nNamed ranges before deletion:");
        foreach (Name n in names)
        {
            Console.WriteLine($"- {n.Text} => {n.RefersTo}");
        }

        // Delete the named range "ObsoleteRange"
        try
        {
            names.Remove(namedRange);
            Console.WriteLine($"\nDeleted named range \"{namedRange}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"\nError while deleting named range \"{namedRange}\": {ex.Message}");
        }

        // Verify removal
        bool existsAfterDeletion = names[namedRange] != null;
        Console.WriteLine($"\nVerification: Named range \"{namedRange}\" exists after deletion? {existsAfterDeletion}");

        // List all named ranges after deletion
        Console.WriteLine("\nNamed ranges after deletion:");
        foreach (Name n in names)
        {
            Console.WriteLine($"- {n.Text} => {n.RefersTo}");
        }

        // Save the workbook
        try
        {
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"\nWorkbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"\nFailed to save workbook: {ex.Message}");
        }
    }
}
