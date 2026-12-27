using System;
using System.IO;
using Aspose.Cells;

namespace FilterPicturesDemo
{
    /// <summary>
    /// Demonstrates how to filter out all pictures when loading a workbook
    /// to improve performance for large files.
    /// </summary>
    class Program
    {
        [STAThread]
        static void Main()
        {
            // Path to the source Excel file (replace with an actual file on your machine)
            const string sourceFile = "LargeWorkbookWithPictures.xlsx";

            // Verify that the source file exists before proceeding
            if (!File.Exists(sourceFile))
            {
                Console.WriteLine($"Error: The file \"{sourceFile}\" was not found.");
                return;
            }

            try
            {
                // Configure LoadOptions to exclude pictures.
                // The property name may vary between Aspose.Cells versions;
                // use LoadDataFilterOptions if LoadDataFilter is unavailable.
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx);

                // Attempt to set the picture filter using the appropriate property.
                // This block handles both possible property names via reflection.
                var loadOptionsType = typeof(LoadOptions);
                var filterProp = loadOptionsType.GetProperty("LoadDataFilter");
                if (filterProp != null && filterProp.CanWrite)
                {
                    filterProp.SetValue(loadOptions,
                        LoadDataFilterOptions.All & ~LoadDataFilterOptions.Picture);
                }
                else
                {
                    // Fallback for older versions where the property is named LoadDataFilterOptions
                    var altProp = loadOptionsType.GetProperty("LoadDataFilterOptions");
                    if (altProp != null && altProp.CanWrite)
                    {
                        altProp.SetValue(loadOptions,
                            LoadDataFilterOptions.All & ~LoadDataFilterOptions.Picture);
                    }
                    else
                    {
                        Console.WriteLine("Warning: Unable to set picture filter; property not found.");
                    }
                }

                // Load the workbook with the specified filter.
                Workbook workbook = new Workbook(sourceFile, loadOptions);

                Console.WriteLine("Workbook loaded successfully without pictures.");
                // Optional: you can work with the workbook here.
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Exception while loading workbook: {ex.Message}");
            }
        }
    }
}