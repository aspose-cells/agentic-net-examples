using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Drawing.Texts;

namespace ApplyShadowToAllTextBoxes
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Usage:
        ///   ApplyShadowToAllTextBoxes.exe [inputFile] [outputFile] [presetName]
        ///   - inputFile  : Path to an existing workbook (optional). If omitted, a new workbook is created.
        ///   - outputFile : Path where the resulting workbook will be saved (required if inputFile is omitted).
        ///   - presetName : Name of the PresetShadowType to apply (optional, defaults to OffsetDiagonalBottomRight).
        /// </summary>
        static void Main(string[] args)
        {
            try
            {
                // Determine parameters
                string inputPath = string.Empty;
                string outputPath = string.Empty;
                string presetName = string.Empty;

                if (args.Length >= 1) inputPath = args[0];
                if (args.Length >= 2) outputPath = args[1];
                if (args.Length >= 3) presetName = args[2];

                // Load or create workbook
                Workbook workbook;
                if (!string.IsNullOrEmpty(inputPath))
                {
                    if (!File.Exists(inputPath))
                    {
                        Console.WriteLine($"Input file \"{inputPath}\" not found.");
                        return;
                    }

                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine("No input file supplied – creating a new workbook with sample text boxes.");
                    workbook = CreateSampleWorkbook();

                    // When we create a new workbook we must have an explicit output path
                    if (string.IsNullOrEmpty(outputPath))
                    {
                        outputPath = "ShadowAppliedSample.xlsx";
                        Console.WriteLine($"No output path supplied – using default \"{outputPath}\".");
                    }
                }

                // Resolve preset enum
                PresetShadowType preset = PresetShadowType.OffsetDiagonalBottomRight; // default
                if (!string.IsNullOrEmpty(presetName))
                {
                    if (!Enum.TryParse(presetName, true, out preset))
                    {
                        Console.WriteLine($"Invalid preset name \"{presetName}\". Falling back to default ({preset}).");
                    }
                }

                // Apply the shadow preset to every text box in the workbook
                ApplyShadowPresetToAllTextBoxes(workbook, preset);

                // Determine output path
                if (string.IsNullOrEmpty(outputPath))
                {
                    // If the user supplied an input file but no output file, overwrite the input
                    outputPath = inputPath;
                }

                Console.WriteLine($"Saving workbook to \"{outputPath}\"...");
                workbook.Save(outputPath);
                Console.WriteLine("Operation completed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Creates a new workbook with a couple of sample text boxes.
        /// This method is used when the user does not provide an existing file.
        /// </summary>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // First sample text box
            int id1 = ws.TextBoxes.Add(2, 1, 200, 100);
            TextBox tb1 = ws.TextBoxes[id1];
            tb1.Text = "First Sample TextBox";
            tb1.Font.Size = 12;
            tb1.Font.IsBold = true;
            tb1.Font.Color = Color.DarkBlue;

            // Second sample text box
            int id2 = ws.TextBoxes.Add(6, 3, 250, 120);
            TextBox tb2 = ws.TextBoxes[id2];
            tb2.Text = "Second Sample TextBox";
            tb2.Font.Size = 11;
            tb2.Font.Color = Color.Maroon;

            return wb;
        }

        /// <summary>
        /// Applies the specified shadow preset to every TextBox shape in all worksheets of the workbook.
        /// </summary>
        /// <param name="workbook">The workbook to process.</param>
        /// <param name="preset">The shadow preset to apply.</param>
        private static void ApplyShadowPresetToAllTextBoxes(Workbook workbook, PresetShadowType preset)
        {
            if (workbook == null) throw new ArgumentNullException(nameof(workbook));

            Console.WriteLine($"Applying shadow preset \"{preset}\" to all text boxes...");

            foreach (Worksheet ws in workbook.Worksheets)
            {
                try
                {
                    TextBoxCollection textBoxes = ws.TextBoxes;
                    int count = textBoxes.Count;

                    Console.WriteLine($"Worksheet \"{ws.Name}\" contains {count} text box(es).");

                    for (int i = 0; i < count; i++)
                    {
                        TextBox tb = textBoxes[i];
                        // Apply preset
                        tb.ShadowEffect.PresetType = preset;

                        // Configure shadow appearance when a preset other than NoShadow is used
                        if (preset != PresetShadowType.NoShadow)
                        {
                            // Create a CellsColor instance and assign the desired System.Drawing.Color
                            CellsColor shadowColor = workbook.CreateCellsColor();
                            shadowColor.Color = Color.Gray;
                            tb.ShadowEffect.Color = shadowColor;

                            tb.ShadowEffect.Size = 5; // size in points
                        }

                        Console.WriteLine($"  Applied to TextBox #{i + 1} (ID={tb.Id})");
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"  Error processing worksheet \"{ws.Name}\": {ex.Message}");
                }
            }
        }
    }
}