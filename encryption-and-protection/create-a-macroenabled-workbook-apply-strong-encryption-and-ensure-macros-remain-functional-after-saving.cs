using Aspose.Cells;
using System;
using System.IO;

class Program
{
    static void Main()
    {
        try
        {
            const string templatePath = "template.xlsm";
            const string outputPath = "encrypted_output.xlsm";
            const string password = "Str0ngP@ssw0rd!";

            // Verify that the template file exists to avoid FileNotFoundException.
            if (!File.Exists(templatePath))
            {
                Console.WriteLine($"Template file not found: {templatePath}");
                return;
            }

            // Load the macro‑enabled workbook. LoadOptions without a specific format lets Aspose.Cells detect the format automatically.
            LoadOptions loadOptions = new LoadOptions();
            Workbook workbook = new Workbook(templatePath, loadOptions);

            // Example modification – you can add any changes you need.
            workbook.Worksheets[0].Cells["A1"].PutValue("Data updated, macros intact");

            // Apply strong encryption by setting a password.
            workbook.Settings.Password = password;

            // Protect the workbook structure (prevents adding/removing/renaming sheets) using the same password.
            workbook.Protect(ProtectionType.Structure, password);

            // Save the workbook as a macro‑enabled file, preserving the VBA project.
            workbook.Save(outputPath, SaveFormat.Xlsm);

            Console.WriteLine($"Workbook saved successfully to {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}