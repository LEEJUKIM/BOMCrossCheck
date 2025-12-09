using System;
using System.Data;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using ExcelDataReader;


namespace BOMCrossCheck
{
    /// <summary>
    /// Excel에서 표(헤더: Byte, Description, Value (Hex), Detail)를 찾아 DataTable로 반환하는 유틸.
    /// - 모든 시트를 순회하여 헤더가 있는 첫 번째 표를 반환
    /// - 헤더는 대/소문자, 공백 차이를 무시하고 매칭
    /// - 빈 행을 만나면 그 표는 종료로 간주
    /// - Byte 칼럼이 "105~191", "105-191" 같이 범위면 각 숫자로 전개
    /// </summary>
    public static class ExcelTableLoader
    {
        public static DataTable Load(string excelPath)
        {
            if (string.IsNullOrWhiteSpace(excelPath))
                throw new ArgumentException("excelPath is null or empty.");

            if (!File.Exists(excelPath))
                throw new FileNotFoundException("Excel file not found.", excelPath);

            // ExcelDataReader - codepage 등록 (특히 .xls에서 필수)
            System.Text.Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);

            // 결과 테이블(컬럼 고정)
            var table = new DataTable("Excel");
            table.Columns.Add("Byte", typeof(string));
            table.Columns.Add("Description", typeof(string));
            table.Columns.Add("Value (Hex)", typeof(string));
            table.Columns.Add("Detail", typeof(string));

            using (var stream = File.Open(excelPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (var reader = ExcelReaderFactory.CreateReader(stream))
            {
                var ds = reader.AsDataSet(new ExcelDataSetConfiguration
                {
                    ConfigureDataTable = _ => new ExcelDataTableConfiguration
                    {
                        UseHeaderRow = false  // 헤더 자동 인식 끄고, 우리가 직접 탐색
                    }
                });

                foreach (DataTable ws in ds.Tables)
                {
                    // 1) 헤더 있는 행 찾기
                    if (!TryFindHeader(ws, out int headerRow, out int idxByte, out int idxDesc, out int idxValHex, out int idxDetail))
                        continue;

                    // 2) 데이터 구간 읽기 (범위 전개 지원)
                    for (int r = headerRow + 1; r < ws.Rows.Count; r++)
                    {
                        var row = ws.Rows[r];

                        string vByte = SafeString(row, idxByte);
                        string vDesc = SafeString(row, idxDesc);
                        string vValHex = SafeString(row, idxValHex);
                        string vDetail = SafeString(row, idxDetail);

                        bool isAllEmpty =
                            string.IsNullOrWhiteSpace(vByte) &&
                            string.IsNullOrWhiteSpace(vDesc) &&
                            string.IsNullOrWhiteSpace(vValHex) &&
                            string.IsNullOrWhiteSpace(vDetail);

                        if (isAllEmpty)
                            break; // 표 끝으로 간주

                        // ---- 범위 전개: "105~191" 또는 "105-191" 지원, 공백 허용 ----
                        // 패턴 예: " 105 ~ 191 ", "105-191"
                        var m = Regex.Match(vByte ?? string.Empty, @"^\s*(\d+)\s*([~\-])\s*(\d+)\s*$");
                        if (m.Success)
                        {
                            int a = int.Parse(m.Groups[1].Value);
                            int b = int.Parse(m.Groups[3].Value);
                            if (a > b) { var t = a; a = b; b = t; }

                            for (int v = a; v <= b; v++)
                            {
                                table.Rows.Add(v.ToString(), vDesc, vValHex, vDetail);
                            }
                        }
                        else
                        {
                            // 단일 값 처리(숫자/문자 그대로)
                            table.Rows.Add(vByte, vDesc, vValHex, vDetail);
                        }
                    }

                    // 첫 표만 반환 (원하면 누적 처리로 변경 가능)
                    if (table.Rows.Count > 0)
                        break;
                }
            }

            return table;
        }

        // === 내부 유틸 ===

        private static bool TryFindHeader(
            DataTable ws,
            out int headerRow,
            out int idxByte, out int idxDesc, out int idxValHex, out int idxDetail)
        {
            headerRow = -1;
            idxByte = idxDesc = idxValHex = idxDetail = -1;

            for (int r = 0; r < ws.Rows.Count; r++)
            {
                var cells = ws.Rows[r].ItemArray.Select(SafeString).ToArray();
                if (cells.All(string.IsNullOrWhiteSpace)) continue;

                idxByte = IndexOf(cells, "Byte");
                idxDesc = IndexOf(cells, "Description");
                idxValHex = IndexOf(cells, "Value (Hex)");
                idxDetail = IndexOf(cells, "Detail");

                if (idxByte >= 0 && idxDesc >= 0 && idxValHex >= 0 && idxDetail >= 0)
                {
                    headerRow = r;
                    return true;
                }
            }
            return false;
        }

        private static string SafeString(object value)
        {
            if (value == null || value == DBNull.Value) return string.Empty;
            return value.ToString()?.Trim() ?? string.Empty;
        }

        private static string SafeString(DataRow row, int index)
        {
            if (index < 0 || index >= row.ItemArray.Length) return string.Empty;
            return SafeString(row[index]);
        }

        /// <summary>
        /// cells 배열에서 target 헤더가 있는 인덱스 반환(대/소문자, 공백, 연속공백 무시)
        /// </summary>
        private static int IndexOf(string[] cells, string target)
        {
            string nt = NormalizeHeader(target);
            for (int i = 0; i < cells.Length; i++)
            {
                if (NormalizeHeader(cells[i]) == nt)
                    return i;
            }
            return -1;
        }

        private static string NormalizeHeader(string s)
        {
            if (string.IsNullOrWhiteSpace(s)) return string.Empty;
            // 공백/탭을 1칸으로, 소문자
            s = Regex.Replace(s.Trim(), @"\s+", " ");
            return s.ToLowerInvariant();
        }
    }
}
