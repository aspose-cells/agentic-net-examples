// Title: Load a password‑protected Excel workbook in C# by prompting the user for the password with Aspose.Cells
// Common Searches: C# console app ask user for password and open encrypted Excel file using Aspose.Cells | How to use LoadOptions.Password to read a protected workbook in Aspose.Cells .NET | Open password‑protected .xlsx file and list worksheet names with Aspose.Cells in C# | Read cell A1 from a password‑protected Excel workbook using Aspose.Cells LoadOptions | Calculate formulas after loading an encrypted workbook with Aspose.Cells
// Tags: Aspose.Cells LoadOptions password property | C# open password protected Excel workbook | list worksheet names Aspose.Cells | read cell A1 value from encrypted workbook | calculate formulas after loading workbook Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace LoadPasswordProtectedWorkbook
{
    // The sample prompts for the file path and password, creates a LoadOptions object with the supplied password, and loads the protected Excel workbook using Aspose.Cells. It then displays the number of worksheets, their names, reads the value of cell A1 from the first sheet, calculates any formulas, and includes optional code to save an unprotected copy, all with proper exception handling.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Prompt for the workbook file path
                Console.Write("Enter the full path to the password‑protected Excel file: ");
                string filePath = Console.ReadLine()?.Trim();

                if (string.IsNullOrEmpty(filePath))
                {
                    Console.WriteLine("File path cannot be empty.");
                    return;
                }

                if (!File.Exists(filePath))
                {
                    Console.WriteLine($"File not found: {filePath}");
                    return;
                }

                // Prompt for the password
                Console.Write("Enter the password: ");
                string password = Console.ReadLine();

                // Prepare load options with the supplied password
                LoadOptions loadOptions = new LoadOptions
                {
                    // The Password property is used to open password‑protected workbooks
                    Password = password
                };

                // Load the workbook using the file path and load options
                using (Workbook workbook = new Workbook(filePath, loadOptions))
                {
                    Console.WriteLine("\nWorkbook loaded successfully.\n");

                    // Display basic information about the workbook
                    Console.WriteLine($"Number of worksheets: {workbook.Worksheets.Count}");
                    Console.WriteLine("Worksheet names:");
                    foreach (Worksheet sheet in workbook.Worksheets)
                    {
                        Console.WriteLine($"- {sheet.Name}");
                    }

                    // Example: read the value of cell A1 from the first worksheet
                    if (workbook.Worksheets.Count > 0)
                    {
                        Worksheet firstSheet = workbook.Worksheets[0];
                        Cell cellA1 = firstSheet.Cells["A1"];
                        object value = cellA1.Value;

                        string displayValue = value != null ? value.ToString() : "(empty)";
                        Console.WriteLine($"\nValue of A1 in sheet \"{firstSheet.Name}\": {displayValue}");
                    }

                    // If the workbook contains formulas, calculate them
                    workbook.CalculateFormula();

                    // Optionally, you could save a copy (unprotected) if needed:
                    // string unprotectedPath = Path.Combine(
                    //     Path.GetDirectoryName(filePath) ?? "",
                    //     Path.GetFileNameWithoutExtension(filePath) + "_unprotected.xlsx");
                    // workbook.Save(unprotectedPath, SaveFormat.Xlsx);
                    // Console.WriteLine($"\nUnprotected copy saved to: {unprotectedPath}");
                }
            }
            catch (Exception ex)
            {
                // Display any errors that occurred during loading or processing
                Console.WriteLine($"\nError: {ex.Message}");
                Console.WriteLine("Stack Trace:");
                Console.WriteLine(ex.StackTrace);
            }
            finally
            {
                Console.WriteLine("\nPress any key to exit...");
                Console.ReadKey();
            }
        }
    }
}
