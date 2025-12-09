using System;
using System.Collections.Generic;
using System.Data;
using System.Data.OleDb;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using Microsoft.Office.Interop.Excel; // Interop fallback (참조 필요)
using DataTable = System.Data.DataTable;

namespace BOMCrossCheck.Services
{
    /// <summary>
    /// Excel BOM을 읽어서 동적 헤더를 찾고,
    /// "Número de Referência"를 콤마 구분자로 펼쳐 행(로우) 확장하여
    /// No | MES Code | Material Description | Qtd | Número de Referência
    /// 구조로 리턴합니다.
    /// </summary>
    public static class ExcelSMTBomService
    {
        /// <summary>
        /// 엑셀 파일에서 첫 워크시트를 읽고, 동적 헤더 탐지 후 펼친 테이블을 반환.
        /// </summary>
        public static DataTable LoadAndFlatten(string excelPath, string fileLabel)
        {
            if (string.IsNullOrWhiteSpace(excelPath) || !File.Exists(excelPath))
                throw new FileNotFoundException(
                       $"{fileLabel}: File not found → {excelPath}", excelPath
                   );

            // 1) 원천 테이블(“있는 그대로”) 읽기
            var raw = TryReadWithOleDb(excelPath) ?? ReadWithInterop(excelPath);

            if (raw == null || raw.Rows.Count == 0)
                throw new InvalidOperationException(
                        $"{fileLabel}: Excel file is empty or could not be parsed ({excelPath})"
                    );

            // 2) 동적 헤더 탐지
            // 헤더 텍스트 예: "Ref.", "Part Number", "Memo"
            var map = FindHeaderMap(raw);
            if (map == null)
                throw new InvalidOperationException(
                        $"{fileLabel}: Required headers were not found in the sheet. " +
                        $"Please verify the template. (File: {Path.GetFileName(excelPath)})"
                    );

            // 3) 헤더 아래의 실제 데이터 영역만 잘라오기
            var body = SliceBody(raw, map.HeaderRowIndex + 1);

            // 4) 필요한 컬럼만 추출해서 표준 컬럼명으로 정리
            // => Ref. | Part Number | Memo
            var projected = ProjectColumns(body, map);

            // 5) Part Number 별 그룹핑 후 No(1..n) 부여
            var numbered = AddNoByPartNumberGroup(projected);

            return numbered;
        }

        #region 1) OleDb로 전체 시트 읽기

        private static DataTable TryReadWithOleDb(string path)
        {
            try
            {
                var ext = Path.GetExtension(path).ToLowerInvariant();
                string provider = "Provider=Microsoft.ACE.OLEDB.12.0;";
                string props = "Excel 12.0 Xml;HDR=NO;IMEX=1";
                if (ext == ".xls") props = "Excel 8.0;HDR=NO;IMEX=1";

                var connStr = $"{provider}Data Source={path};Extended Properties=\"{props}\";";

                using (var conn = new OleDbConnection(connStr))
                {
                    conn.Open();

                    var schema = conn.GetOleDbSchemaTable(OleDbSchemaGuid.Tables, null);
                    if (schema == null || schema.Rows.Count == 0)
                        throw new InvalidOperationException("No schema rows returned.");

                    // 첫 번째 워크시트 이름 찾기
                    string firstSheet = null;

                    foreach (DataRow r in schema.Rows)
                    {
                        var type = r.Field<string>("TABLE_TYPE");
                        if (!string.Equals(type, "TABLE", StringComparison.OrdinalIgnoreCase))
                            continue;

                        var name = r.Field<string>("TABLE_NAME");
                        if (string.IsNullOrEmpty(name))
                            continue;

                        // 앞뒤 따옴표 정리
                        name = NormalizeTableName(name);
                        if (string.IsNullOrEmpty(name))
                            continue;

                        // 네임드 레인지(정의 이름) 제외
                        if (IsNameDefinedRange(name))
                            continue;

                        // 워크시트만 ($ 로 끝나는 것)
                        var nn = name.EndsWith("'") ? name.TrimEnd('\'') : name;
                        if (nn.EndsWith("$"))
                        {
                            firstSheet = nn;
                            break;
                        }
                    }

                    if (firstSheet == null)
                        throw new InvalidOperationException("No visible worksheet found.");

                    var sheetSqlName = firstSheet.Replace("'", "''");

                    using (var cmd = new OleDbCommand($"SELECT * FROM [{sheetSqlName}]", conn))
                    using (var da = new OleDbDataAdapter(cmd))
                    {
                        var dt = new DataTable();
                        da.Fill(dt);
                        return dt;
                    }
                }
            }
            catch
            {
                // ACE 미설치 등 → Interop fallback
                return null;
            }
        }

        #endregion

        #region 2) Interop.Excel 로 전체 시트 읽기 (Fallback)

        private static DataTable ReadWithInterop(string path)
        {
            Application app = null;
            Workbook wb = null;
            Worksheet ws = null;
            try
            {
                app = new Application { Visible = false, DisplayAlerts = false };
                wb = app.Workbooks.Open(path, ReadOnly: true);
                ws = wb.Worksheets[1] as Worksheet;

                Range used = ws.UsedRange;
                object[,] data = used.Value2 as object[,];
                var dt = new DataTable();

                if (data == null)
                    return dt;

                int rows = data.GetLength(0);
                int cols = data.GetLength(1);

                for (int c = 1; c <= cols; c++)
                    dt.Columns.Add($"F{c}");

                for (int r = 1; r <= rows; r++)
                {
                    var dr = dt.NewRow();
                    for (int c = 1; c <= cols; c++)
                        dr[c - 1] = data[r, c];
                    dt.Rows.Add(dr);
                }

                return dt;
            }
            finally
            {
                if (wb != null) { wb.Close(false); Marshal.ReleaseComObject(wb); }
                if (ws != null) Marshal.ReleaseComObject(ws);
                if (app != null) { app.Quit(); Marshal.ReleaseComObject(app); }
            }
        }

        #endregion

        #region 3) 동적 헤더 탐지

        private static HeaderMap FindHeaderMap(DataTable raw)
        {
            for (int r = 0; r < raw.Rows.Count; r++)
            {
                var row = raw.Rows[r];

                var normCells = Enumerable.Range(0, raw.Columns.Count)
                    .Select(ci => NormalizeHeader(row[ci]?.ToString()))
                    .ToArray();

                // 엑셀 헤더 예:
                // "Ref."        -> normalize -> "ref"
                // "Part Number" ->           -> "partnumber"
                // "Memo"        ->           -> "memo"
                int idxRef = Array.FindIndex(normCells, s => s == "ref");
                int idxPart = Array.FindIndex(normCells, s => s == "partnumber");
                int idxMemo = Array.FindIndex(normCells, s => s == "memo");

                if (idxRef >= 0 && idxPart >= 0 && idxMemo >= 0)
                {
                    return new HeaderMap
                    {
                        HeaderRowIndex = r,
                        Ref = idxRef,
                        PartNumber = idxPart,
                        Memo = idxMemo
                    };
                }
            }

            return null;
        }

        #endregion

        #region 4) 헤더 아래만 잘라오기

        private static DataTable SliceBody(DataTable raw, int startRow)
        {
            var body = raw.Clone();

            for (int r = startRow; r < raw.Rows.Count; r++)
            {
                bool allEmpty = true;

                foreach (var obj in raw.Rows[r].ItemArray)
                {
                    if (!IsNullOrWhite(obj))
                    {
                        allEmpty = false;
                        break;
                    }
                }

                if (allEmpty) continue;

                body.Rows.Add(raw.Rows[r].ItemArray);
            }

            return body;
        }

        #endregion

        #region 5) 필요한 컬럼만 추출 (Ref. | Part Number | Memo)

        private static DataTable ProjectColumns(DataTable body, HeaderMap map)
        {
            var dt = new DataTable();
            dt.Columns.Add("Ref.", typeof(string));
            dt.Columns.Add("Part Number", typeof(string));
            dt.Columns.Add("Memo", typeof(string));

            foreach (DataRow r in body.Rows)
            {
                var refVal = SafeString(r, map.Ref);
                var part = SafeString(r, map.PartNumber);
                var memo = SafeString(r, map.Memo);

                // 완전 빈 행은 skip
                if (string.IsNullOrWhiteSpace(refVal) &&
                    string.IsNullOrWhiteSpace(part) &&
                    string.IsNullOrWhiteSpace(memo))
                    continue;

                var row = dt.NewRow();
                row["Ref."] = refVal;
                row["Part Number"] = part;
                row["Memo"] = memo;
                dt.Rows.Add(row);
            }

            return dt;
        }

        #endregion

        #region 6) Part Number 그룹핑 후 No(1..n) 부여

        /// <summary>
        /// Part Number 별로 그룹핑해서
        /// 각 그룹 안에서 No = 1..n을 부여합니다.
        /// 
        /// 같은 Part Number가 엑셀 상에서 떨어져 있어도,
        /// 최초 등장 순서 기준으로 그룹 순서를 정하고,
        /// 그룹 내부에서는 원래 순서를 유지합니다.
        /// </summary>
        private static DataTable AddNoByPartNumberGroup(DataTable src)
        {
            var result = new DataTable();
            result.Columns.Add("No", typeof(int));
            result.Columns.Add("Ref.", typeof(string));
            result.Columns.Add("Part Number", typeof(string));
            result.Columns.Add("Memo", typeof(string));

            // 인덱스를 붙여서 원본 순서 기억
            var rowsWithIndex = src.AsEnumerable()
                                   .Select((row, idx) => new { Row = row, Index = idx })
                                   .ToList();

            // Part Number 기준 그룹핑
            var groups = rowsWithIndex
                .Where(x => !string.IsNullOrWhiteSpace(x.Row.Field<string>("Part Number")))
                .GroupBy(x => x.Row.Field<string>("Part Number"))
                // Part Number 그룹 순서는 "해당 Part Number가 처음 나타난 인덱스" 기준
                .OrderBy(g => g.Min(x => x.Index));

            foreach (var grp in groups)
            {
                int runningNo = 1;

                // 그룹 내부는 원본 등장 순서 유지
                foreach (var x in grp.OrderBy(v => v.Index))
                {
                    var srcRow = x.Row;

                    var nrow = result.NewRow();
                    nrow["No"] = runningNo++;
                    nrow["Ref."] = srcRow.Field<string>("Ref.") ?? string.Empty;
                    nrow["Part Number"] = srcRow.Field<string>("Part Number") ?? string.Empty;
                    nrow["Memo"] = srcRow.Field<string>("Memo") ?? string.Empty;

                    result.Rows.Add(nrow);
                }
            }

            return result;
        }

        #endregion

        #region 유틸

        private sealed class HeaderMap
        {
            public int HeaderRowIndex { get; set; }
            public int Ref { get; set; }
            public int PartNumber { get; set; }
            public int Memo { get; set; }
        }

        private static string NormalizeHeader(string s)
        {
            if (string.IsNullOrWhiteSpace(s)) return string.Empty;
            s = s.Trim();

            // 악센트 제거
            var formD = s.Normalize(NormalizationForm.FormD);
            var sb = new StringBuilder(formD.Length);
            foreach (var ch in formD)
            {
                var uc = CharUnicodeInfo.GetUnicodeCategory(ch);
                if (uc != UnicodeCategory.NonSpacingMark)
                    sb.Append(ch);
            }
            var noAccent = sb.ToString().Normalize(NormalizationForm.FormC);

            // 공백/구두점/특수문자 제거 & 소문자
            var compact = Regex.Replace(noAccent, @"[\s\p{P}\p{S}]+", "");
            return compact.ToLowerInvariant();
        }

        private static bool IsNullOrWhite(object o)
            => o == null || string.IsNullOrWhiteSpace(Convert.ToString(o));

        private static string SafeString(DataRow r, int colIndex)
        {
            if (r == null) return string.Empty;
            if (colIndex < 0 || colIndex >= r.Table.Columns.Count) return string.Empty;

            var v = r[colIndex];
            return v == null ? string.Empty : Convert.ToString(v)?.Trim() ?? string.Empty;
        }

        private static string NormalizeTableName(string name)
        {
            if (string.IsNullOrEmpty(name)) return null;

            var s = name.Trim();

            // 앞뒤 작은따옴표 제거
            if (s.Length >= 2 && s[0] == '\'' && s[s.Length - 1] == '\'')
                s = s.Substring(1, s.Length - 2);

            // 뒤쪽에 남는 공백/제어문자 정리
            s = s.TrimEnd(' ', '\t', '\r', '\n', '\0', (char)0xFEFF, (char)0x200B);

            return s;
        }

        private static bool IsNameDefinedRange(string n)
        {
            if (string.IsNullOrEmpty(n)) return false;

            return n.IndexOf("_xlnm#", StringComparison.OrdinalIgnoreCase) >= 0
                || n.IndexOf("Print_Area", StringComparison.OrdinalIgnoreCase) >= 0
                || n.IndexOf("FilterDatabase", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        #endregion
    }
}
