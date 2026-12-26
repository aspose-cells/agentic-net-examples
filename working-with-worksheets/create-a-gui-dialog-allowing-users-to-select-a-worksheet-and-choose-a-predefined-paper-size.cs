using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsWorksheetPaperSizeDemo
{
    /// <summary>
    /// Application entry point.
    /// </summary>
    internal static class Program
    {
        // Supported paper sizes (Aspose.Cells uses PaperSizeType enum)
        private static readonly PaperSizeType[] SupportedPaperSizes = new[]
        {
            PaperSizeType.PaperA4,
            PaperSizeType.PaperLetter,
            PaperSizeType.PaperLegal,
            PaperSizeType.PaperTabloid,
            PaperSizeType.PaperExecutive
        };

        private static void Main()
        {
            try
            {
                Console.WriteLine("=== Aspose.Cells – Worksheet Paper Size Selector ===");
                string workbookPath = PromptForWorkbookPath();
                if (string.IsNullOrWhiteSpace(workbookPath))
                {
                    Console.WriteLine("No workbook selected. Exiting.");
                    return;
                }

                Workbook workbook = LoadWorkbook(workbookPath);
                if (workbook == null)
                {
                    Console.WriteLine("Failed to load workbook. Exiting.");
                    return;
                }

                Worksheet selectedWorksheet = PromptForWorksheet(workbook);
                if (selectedWorksheet == null)
                {
                    Console.WriteLine("No worksheet selected. Exiting.");
                    return;
                }

                PaperSizeType selectedPaperSize = PromptForPaperSize();
                if ((int)selectedPaperSize == 0)
                {
                    Console.WriteLine("No paper size selected. Exiting.");
                    return;
                }

                // Apply the selected paper size.
                selectedWorksheet.PageSetup.PaperSize = selectedPaperSize;
                Console.WriteLine($"Paper size set to {selectedPaperSize} for worksheet \"{selectedWorksheet.Name}\".");

                // Prompt for save location.
                string savePath = PromptForSavePath();
                if (!string.IsNullOrWhiteSpace(savePath))
                {
                    SaveWorkbook(workbook, savePath);
                }
                else
                {
                    Console.WriteLine("Save operation cancelled.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }

        /// <summary>
        /// Prompts the user to enter the path of the workbook to load.
        /// </summary>
        private static string PromptForWorkbookPath()
        {
            Console.Write("Enter the full path of the Excel workbook to load: ");
            string path = Console.ReadLine()?.Trim('\"');

            if (string.IsNullOrWhiteSpace(path))
                return null;

            if (!File.Exists(path))
            {
                Console.WriteLine("File not found. Please ensure the path is correct.");
                return null;
            }

            return path;
        }

        /// <summary>
        /// Loads a workbook from the specified file path.
        /// </summary>
        private static Workbook LoadWorkbook(string path)
        {
            try
            {
                return new Workbook(path);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading workbook: {ex.Message}");
                return null;
            }
        }

        /// <summary>
        /// Prompts the user to select a worksheet from the loaded workbook.
        /// </summary>
        private static Worksheet PromptForWorksheet(Workbook workbook)
        {
            Console.WriteLine("\nAvailable worksheets:");
            for (int i = 0; i < workbook.Worksheets.Count; i++)
            {
                Console.WriteLine($"{i + 1}. {workbook.Worksheets[i].Name}");
            }

            Console.Write("Select a worksheet by number: ");
            if (int.TryParse(Console.ReadLine(), out int index) &&
                index >= 1 && index <= workbook.Worksheets.Count)
            {
                return workbook.Worksheets[index - 1];
            }

            Console.WriteLine("Invalid selection.");
            return null;
        }

        /// <summary>
        /// Prompts the user to select a paper size from the predefined list.
        /// </summary>
        private static PaperSizeType PromptForPaperSize()
        {
            Console.WriteLine("\nSupported paper sizes:");
            for (int i = 0; i < SupportedPaperSizes.Length; i++)
            {
                Console.WriteLine($"{i + 1}. {SupportedPaperSizes[i]}");
            }

            Console.Write("Select a paper size by number: ");
            if (int.TryParse(Console.ReadLine(), out int index) &&
                index >= 1 && index <= SupportedPaperSizes.Length)
            {
                return SupportedPaperSizes[index - 1];
            }

            Console.WriteLine("Invalid selection.");
            return 0;
        }

        /// <summary>
        /// Prompts the user to enter a path where the modified workbook will be saved.
        /// </summary>
        private static string PromptForSavePath()
        {
            Console.Write("\nEnter the full path to save the modified workbook (or leave empty to cancel): ");
            string path = Console.ReadLine()?.Trim('\"');

            if (string.IsNullOrWhiteSpace(path))
                return null;

            // Ensure the directory exists.
            string directory = Path.GetDirectoryName(path);
            if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
            {
                try
                {
                    Directory.CreateDirectory(directory);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to create directory: {ex.Message}");
                    return null;
                }
            }

            return path;
        }

        /// <summary>
        /// Saves the workbook to the specified file path.
        /// </summary>
        private static void SaveWorkbook(Workbook workbook, string path)
        {
            try
            {
                workbook.Save(path, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to: {path}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving workbook: {ex.Message}");
            }
        }
    }
}