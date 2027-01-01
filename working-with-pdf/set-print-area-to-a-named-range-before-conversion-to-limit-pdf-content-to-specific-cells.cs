using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Paths – adjust as needed or pass via command‑line arguments
        string inputFile = "input.xlsx";
        string outputFile = "output.pdf";
        string rangeName = "PrintRange";

        // Verify that the input workbook exists to avoid FileNotFoundException
        if (!File.Exists(inputFile))
        {
            Console.WriteLine($"Input file \"{inputFile}\" not found.");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputFile);
            Worksheet sheet = workbook.Worksheets[0];

            // ------------------------------------------------------------
            // 1. Ensure a named range exists (names are stored at the worksheet collection level)
            // ------------------------------------------------------------
            NameCollection names = workbook.Worksheets.Names;
            Name namedRange = null;

            foreach (Name n in names)
            {
                if (string.Equals(n.Text, rangeName, StringComparison.OrdinalIgnoreCase))
                {
                    namedRange = n;
                    break;
                }
            }

            if (namedRange == null)
            {
                // Create a new named range that covers the cells you want in the PDF.
                // Example: cells A1 through D10 on the current sheet.
                string refersTo = $"{sheet.Name}!A1:D10";

                // Add the name and then set its reference.
                int index = names.Add(rangeName);
                namedRange = names[index];
                namedRange.RefersTo = refersTo;

                Console.WriteLine($"Created named range \"{rangeName}\" referring to {namedRange.RefersTo}.");
            }
            else
            {
                Console.WriteLine($"Named range \"{rangeName}\" already exists with reference {namedRange.RefersTo}.");
            }

            // ------------------------------------------------------------
            // 2. Set the worksheet's print area to the named range.
            // ------------------------------------------------------------
            sheet.PageSetup.PrintArea = namedRange.RefersTo;
            Console.WriteLine($"Print area set to {sheet.PageSetup.PrintArea}.");

            // ------------------------------------------------------------
            // 3. Convert the workbook to PDF – only the defined print area will be exported.
            // ------------------------------------------------------------
            // Ensure the output directory exists
            string outputDir = Path.GetDirectoryName(outputFile);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            workbook.Save(outputFile, SaveFormat.Pdf);
            Console.WriteLine($"PDF successfully saved to \"{outputFile}\".");
        }
        catch (Exception ex)
        {
            // Report any errors – do not hide failures.
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}