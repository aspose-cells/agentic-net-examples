using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        const string inputPath = "input.xlsx";
        const string outputPath = "output.xlsx";

        // Verify that the input file exists to avoid FileNotFoundException
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Input file \"{inputPath}\" not found.");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);

            // Counters for each cell data type
            int stringCount = 0;
            int numericCount = 0;
            int boolCount = 0;
            int dateCount = 0;
            int errorCount = 0;
            int formulaCount = 0;
            int blankCount = 0;
            int unknownCount = 0;

            // Iterate through all worksheets
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Get the used range of the worksheet to avoid scanning empty cells
                Aspose.Cells.Range usedRange = sheet.Cells.MaxDisplayRange;

                // Iterate through each cell in the used range
                foreach (Cell cell in usedRange)
                {
                    // Count formula cells separately (Cell.Type may not include IsFormula in some versions)
                    if (cell.IsFormula)
                    {
                        formulaCount++;
                    }

                    switch (cell.Type)
                    {
                        case CellValueType.IsString:
                            stringCount++;
                            break;
                        case CellValueType.IsNumeric:
                            numericCount++;
                            break;
                        case CellValueType.IsBool:
                            boolCount++;
                            break;
                        case CellValueType.IsDateTime:
                            dateCount++;
                            break;
                        case CellValueType.IsError:
                            errorCount++;
                            break;
                        case CellValueType.IsNull:
                            blankCount++;
                            break;
                        default:
                            unknownCount++;
                            break;
                    }
                }
            }

            // Output the results
            Console.WriteLine("Cell type counts:");
            Console.WriteLine($"String   : {stringCount}");
            Console.WriteLine($"Numeric  : {numericCount}");
            Console.WriteLine($"Boolean  : {boolCount}");
            Console.WriteLine($"DateTime : {dateCount}");
            Console.WriteLine($"Error    : {errorCount}");
            Console.WriteLine($"Formula  : {formulaCount}");
            Console.WriteLine($"Blank    : {blankCount}");
            Console.WriteLine($"Unknown  : {unknownCount}");

            // Save the workbook (if any modifications were made)
            workbook.Save(outputPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}