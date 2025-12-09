using System;
using System.Data;

namespace BOMCrossCheck.Services
{
    public static class ExcelDataService
    {
        public static DataTable LoadToTable(string excelPath)
        {
            if (string.IsNullOrWhiteSpace(excelPath))
                throw new ArgumentException("Excel path is null or empty.", nameof(excelPath));

            return ExcelTableLoader.Load(excelPath);
        }
    }
}
