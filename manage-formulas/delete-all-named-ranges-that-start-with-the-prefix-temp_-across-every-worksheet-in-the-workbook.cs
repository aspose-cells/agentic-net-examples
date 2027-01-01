using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Paths – adjust as needed
        const string inputFile = "input.xlsx";
        const string outputFile = "output.xlsx";

        try
        {
            // Verify that the input file exists to avoid FileNotFoundException
            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Input file \"{inputFile}\" not found.");
                return;
            }

            // Load the workbook
            Workbook workbook = new Workbook(inputFile);

            // Access the collection of named ranges (names) in the workbook
            NameCollection names = workbook.Worksheets.Names;

            // Gather indices of names that start with the prefix "Temp_"
            List<int> indicesToDelete = new List<int>();
            for (int i = 0; i < names.Count; i++)
            {
                // The Name class uses the Text property to get the defined name
                string definedName = names[i].Text;
                if (!string.IsNullOrEmpty(definedName) &&
                    definedName.StartsWith("Temp_", StringComparison.OrdinalIgnoreCase))
                {
                    indicesToDelete.Add(i);
                }
            }

            // Remove the identified names in reverse order to keep indices valid
            foreach (int idx in indicesToDelete.OrderByDescending(i => i))
            {
                Console.WriteLine($"Deleting named range: {names[idx].Text}");
                names.RemoveAt(idx);
            }

            // Save the modified workbook
            workbook.Save(outputFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outputFile}\" with the specified named ranges removed.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}