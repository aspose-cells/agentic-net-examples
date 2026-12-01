// Title: Create a C# console app that lets users select a worksheet and apply a predefined paper size with Aspose.Cells
// Common Searches: how to prompt user to choose a worksheet and set its paper size using Aspose.Cells in C# | C# console program to load an Excel file, list worksheets, and apply a specific PaperSizeType with Aspose.Cells | using Aspose.Cells to change page setup paper size for a selected sheet from a command line interface | save a modified workbook after changing worksheet paper size in a C# console application | example of Aspose.Cells PaperSizeType enumeration usage in an interactive console app
// Tags: Aspose.Cells set worksheet paper size | C# console worksheet selector Aspose.Cells | Aspose.Cells PaperSizeType enumeration | apply page setup to Excel sheet programmatically | save modified workbook with Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsWorksheetPaperSizeSelector
{
    // This C# console application uses Aspose.Cells to load an Excel workbook, displays the available worksheets for the user to pick, presents a list of predefined PaperSizeType values, applies the chosen paper size to the selected worksheet's PageSetup, and saves the updated workbook to a user‑specified location.
    class Program
    {
        [STAThread]
        static void Main()
        {
            try
            {
                // Prompt for workbook path.
                string inputPath = PromptOpenWorkbook();
                if (string.IsNullOrWhiteSpace(inputPath))
                {
                    Console.WriteLine("No workbook path provided. Exiting.");
                    return;
                }

                // Verify file existence.
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"File not found: {inputPath}");
                    return;
                }

                // Load workbook.
                Workbook workbook = new Workbook(inputPath);

                // Ensure there is at least one worksheet.
                if (workbook.Worksheets.Count == 0)
                {
                    Console.WriteLine("The workbook does not contain any worksheets.");
                    return;
                }

                // Let user select a worksheet.
                int wsIndex = PromptWorksheetSelection(workbook);
                if (wsIndex < 0) return;

                // Let user select a paper size.
                PaperSizeType? chosenSize = PromptPaperSizeSelection();
                if (!chosenSize.HasValue) return;

                // Apply paper size.
                Worksheet selectedWorksheet = workbook.Worksheets[wsIndex];
                selectedWorksheet.PageSetup.PaperSize = chosenSize.Value;

                // Prompt for save location.
                string savePath = PromptSaveWorkbook(inputPath);
                if (string.IsNullOrWhiteSpace(savePath)) return;

                // Save modified workbook.
                try
                {
                    workbook.Save(savePath, SaveFormat.Xlsx);
                    Console.WriteLine($"Worksheet \"{selectedWorksheet.Name}\" saved with paper size {chosenSize.Value} to {savePath}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to save workbook: {ex.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An unexpected error occurred: {ex.Message}");
            }
        }

        // Reads workbook path from console.
        private static string PromptOpenWorkbook()
        {
            Console.Write("Enter full path to the Excel workbook: ");
            return Console.ReadLine();
        }

        // Displays worksheets and returns selected index.
        private static int PromptWorksheetSelection(Workbook workbook)
        {
            Console.WriteLine("Select a worksheet:");
            for (int i = 0; i < workbook.Worksheets.Count; i++)
            {
                Console.WriteLine($"{i}: {workbook.Worksheets[i].Name}");
            }
            Console.Write("Enter worksheet number (or blank to cancel): ");
            string input = Console.ReadLine();
            if (string.IsNullOrWhiteSpace(input)) return -1;
            if (int.TryParse(input, out int index) && index >= 0 && index < workbook.Worksheets.Count)
                return index;
            Console.WriteLine("Invalid selection.");
            return -1;
        }

        // Displays a subset of paper sizes and returns the chosen one.
        private static PaperSizeType? PromptPaperSizeSelection()
        {
            var sizes = new[]
            {
                PaperSizeType.PaperA4,
                PaperSizeType.PaperLetter,
                PaperSizeType.PaperLegal,
                PaperSizeType.PaperTabloid,
                PaperSizeType.PaperA3,
                PaperSizeType.PaperA5,
                PaperSizeType.PaperB5,
                PaperSizeType.PaperExecutive
            };
            Console.WriteLine("Select a paper size:");
            for (int i = 0; i < sizes.Length; i++)
            {
                Console.WriteLine($"{i}: {sizes[i]}");
            }
            Console.Write("Enter paper size number (or blank to cancel): ");
            string input = Console.ReadLine();
            if (string.IsNullOrWhiteSpace(input)) return null;
            if (int.TryParse(input, out int index) && index >= 0 && index < sizes.Length)
                return sizes[index];
            Console.WriteLine("Invalid selection.");
            return null;
        }

        // Prompts for save path, using a default filename if none provided.
        private static string PromptSaveWorkbook(string originalPath)
        {
            string defaultName = Path.GetFileNameWithoutExtension(originalPath) + "_Modified.xlsx";
            Console.Write($"Enter path to save the modified workbook (default: {defaultName}): ");
            string input = Console.ReadLine();
            if (string.IsNullOrWhiteSpace(input))
                input = defaultName;

            string dir = Path.GetDirectoryName(input);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
            {
                try { Directory.CreateDirectory(dir); } catch { /* ignore */ }
            }
            return input;
        }
    }
}
