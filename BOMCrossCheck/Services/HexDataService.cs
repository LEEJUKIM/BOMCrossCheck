using System;
using System.Data;
using System.IO;
using System.Collections.Generic;

namespace BOMCrossCheck.Services
{
    public static class HexDataService
    {
        public static DataTable LoadToTable(string hexFilePath)
        {
            if (string.IsNullOrWhiteSpace(hexFilePath) || !File.Exists(hexFilePath))
                throw new FileNotFoundException("Hex file not found.", hexFilePath);

            string[] lines = File.ReadAllLines(hexFilePath);
            List<byte> bytes = IntelHexParser.Parse(lines);
            return IntelHexParser.BuildHexDataTable(bytes); // 기존 정적 메서드 public 유지
        }
    }
}
