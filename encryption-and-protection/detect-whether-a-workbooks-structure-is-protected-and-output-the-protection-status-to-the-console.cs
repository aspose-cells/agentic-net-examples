using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            const string inputPath = "input.xlsx";

            // Verify that the input file exists to prevent FileNotFoundException
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: {inputPath}");
                return;
            }

            // Load the workbook from the file
            Workbook workbook = new Workbook(inputPath);

            // Determine if the workbook structure is protected.
            // Use reflection to handle possible differences in API versions.
            bool isStructureProtected = false;
            var settingsType = workbook.Settings.GetType();

            var protectProp = settingsType.GetProperty("ProtectStructure");
            if (protectProp != null && protectProp.PropertyType == typeof(bool))
            {
                isStructureProtected = (bool)protectProp.GetValue(workbook.Settings);
            }
            else
            {
                // Fallback for older versions that might expose a different property name
                var altProp = settingsType.GetProperty("IsStructureProtected");
                if (altProp != null && altProp.PropertyType == typeof(bool))
                {
                    isStructureProtected = (bool)altProp.GetValue(workbook.Settings);
                }
            }

            Console.WriteLine("Workbook structure protection: " + (isStructureProtected ? "Enabled" : "Disabled"));
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}