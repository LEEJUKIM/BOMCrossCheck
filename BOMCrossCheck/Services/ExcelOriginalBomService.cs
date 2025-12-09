using System;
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
    public static class ExcelOriginalBomService
    {
        // 요구되는 5개 헤더의 “정규화 키” (악센트 제거/공백 무시/케이스 무시)
        private static readonly string[] RequiredHeaders =
        {
            "no",
            "mescode",
            "materialdescription",
            "qtd",
            "numerodereferencia"
        };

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

            // 2) 동적 헤더 탐지 (행을 위에서부터 스캔하며 RequiredHeaders를 모두 포함하는 행을 찾음)
            var map = FindHeaderMap(raw);
            if (map == null)
                throw new InvalidOperationException(
                    $"{fileLabel}: Required headers were not found in the sheet. " +
                    $"Please verify the template. (File: {Path.GetFileName(excelPath)})"
                );

            // 3) 헤더 아래의 실제 데이터 영역만 잘라오기
            var body = SliceBody(raw, map.HeaderRowIndex + 1);

            // 4) 필요한 컬럼만 추출하여 “표준 컬럼명”으로 정리
            var normalized = ProjectColumns(body, map);

            // 5) Número de Referência를 펼쳐(콤마로 split) 행 확장
            var flattened = ExpandReferenceRows(normalized);

            // 6) 최종 컬럼명/순서 맞춤
            return ReorderAndRename(flattened);
        }

        // == 1) OleDb로 전체 시트 읽기 ==
        private static DataTable TryReadWithOleDb(string path)
        {
            try
            {
                // xlsx: ACE 12.0 / 16.0
                var ext = Path.GetExtension(path).ToLowerInvariant();
                string provider = "Provider=Microsoft.ACE.OLEDB.12.0;";
                string props = "Excel 12.0 Xml;HDR=NO;IMEX=1";
                if (ext == ".xls") props = "Excel 8.0;HDR=NO;IMEX=1";

                var connStr = $"{provider}Data Source={path};Extended Properties=\"{props}\";";
                using (var conn = new OleDbConnection(connStr))
                {
                    conn.Open();
                    // 첫 시트 이름 얻기
                    var schema = conn.GetOleDbSchemaTable(OleDbSchemaGuid.Tables, null);
                    
                    var firstSheet = schema != null
                    ? schema.AsEnumerable()
                        .Where(r => string.Equals(r.Field<string>("TABLE_TYPE"), "TABLE", StringComparison.OrdinalIgnoreCase))
                        .Select(r =>
                        {
                            var name = r.Field<string>("TABLE_NAME");
                            return name != null ? name.Trim() : null;
                        })
                        .Where(n => !string.IsNullOrEmpty(n))
                        // 이름정의(_xlnm#...) 제외
                        .Where(n => !n.Contains("_xlnm#"))
                        // 앞뒤 작은따옴표 제거 (시트명이 특수문자/공백 포함 시 ACE가 '...$'로 감쌈)
                        .Select(n =>
                        {
                            var s = n;
                            if (s.StartsWith("'") && s.EndsWith("'") && s.Length >= 2)
                                s = s.Substring(1, s.Length - 2);
                            return s;
                        })
                        // 최종적으로 $로 끝나는 (워크시트)만
                        .FirstOrDefault(n => n.EndsWith("$"))
                    : null;

                    if (firstSheet == null)
                        throw new InvalidOperationException("No visible worksheet found.");

                    using (var cmd = new OleDbCommand($"SELECT * FROM [{firstSheet}]", conn))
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
                // ACE가 없거나 접근 실패 → Interop fallback 로 진행
                return null;
            }
        }

        // == 2) Interop.Excel 로 전체 시트 읽기 (Fallback) ==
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

        // == 3) 동적 헤더 탐지 ==
        private static HeaderMap FindHeaderMap(DataTable raw)
        {
            for (int r = 0; r < raw.Rows.Count; r++)
            {
                var row = raw.Rows[r];
                var normCells = Enumerable.Range(0, raw.Columns.Count)
                    .Select(ci => NormalizeHeader(row[ci]?.ToString()))
                    .ToArray();

                // 각 필요 헤더가 어떤 컬럼에 들어있는지 매핑
                int idxNo = Array.FindIndex(normCells, s => s == "no");
                int idxMes = Array.FindIndex(normCells, s => s == "mescode");
                int idxDesc = Array.FindIndex(normCells, s => s == "materialdescription");
                int idxQtd = Array.FindIndex(normCells, s => s == "qtd");
                int idxRef = Array.FindIndex(normCells, s => s == "numerodereferencia");

                if (idxNo >= 0 && idxMes >= 0 && idxDesc >= 0 && idxQtd >= 0 && idxRef >= 0)
                {
                    return new HeaderMap
                    {
                        HeaderRowIndex = r,
                        No = idxNo,
                        MesCode = idxMes,
                        MaterialDescription = idxDesc,
                        Qtd = idxQtd,
                        NumeroReferencia = idxRef
                    };
                }
            }
            return null;
        }

        // == 4) 헤더 아래만 잘라오기 ==
        private static DataTable SliceBody(DataTable raw, int startRow)
        {
            var body = raw.Clone();
            for (int r = startRow; r < raw.Rows.Count; r++)
            {
                // 완전 빈 줄 skip
                bool allEmpty = true;
                foreach (var obj in raw.Rows[r].ItemArray)
                {
                    if (!IsNullOrWhite(obj))
                    {
                        allEmpty = false; break;
                    }
                }
                if (allEmpty) continue;

                body.Rows.Add(raw.Rows[r].ItemArray);
            }
            return body;
        }

        // == 5) 필요한 컬럼만 추출(표준 컬럼명으로) ==
        private static DataTable ProjectColumns(DataTable body, HeaderMap map)
        {
            var dt = new DataTable();
            dt.Columns.Add("No", typeof(string));
            dt.Columns.Add("MES Code", typeof(string));
            dt.Columns.Add("Material Description", typeof(string));
            dt.Columns.Add("Qtd", typeof(int));
            dt.Columns.Add("Número de Referência", typeof(string));

            foreach (DataRow r in body.Rows)
            {
                var no = r.SafeString(map.No);
                var mes = r.SafeString(map.MesCode);
                var desc = r.SafeString(map.MaterialDescription);
                var qtd = r.SafeInt(map.Qtd);
                var refs = r.SafeString(map.NumeroReferencia);

                // 완전 빈 행은 skip
                if (string.IsNullOrWhiteSpace(mes) &&
                    string.IsNullOrWhiteSpace(desc) &&
                    string.IsNullOrWhiteSpace(refs))
                    continue;

                var row = dt.NewRow();
                row["No"] = no;
                row["MES Code"] = mes;
                row["Material Description"] = desc;
                row["Qtd"] = qtd;
                row["Número de Referência"] = refs;
                dt.Rows.Add(row);
            }
            return dt;
        }

        // == 6) “Número de Referência” 펼치기 ==
        private static DataTable ExpandReferenceRows(DataTable src)
        {
            var result = new DataTable();
            result.Columns.Add("No", typeof(int));
            result.Columns.Add("MES Code", typeof(string));
            result.Columns.Add("Material Description", typeof(string));
            result.Columns.Add("Qtd", typeof(int));
            result.Columns.Add("Número de Referência", typeof(string));

            // 그룹별 No를 다시 1부터 부여 (예시 요구사항과 동일)
            foreach (var grp in src.AsEnumerable()
                                   .GroupBy(r => new
                                   {
                                       MES = r.Field<string>("MES Code") ?? "",
                                       DESC = r.Field<string>("Material Description") ?? "",
                                       QTD = r.Field<int?>("Qtd") ?? 0
                                   }))
            {
                int runningNo = 1;
                foreach (var r in grp)
                {
                    var refs = SplitRefs(r.Field<string>("Número de Referência"));
                    if (refs.Length == 0)
                    {
                        // 참조가 비어도 한 줄 뽑고 싶다면 주석 해제
                        // var nrow = result.NewRow();
                        // nrow["No"] = runningNo++;
                        // nrow["MES Code"] = grp.Key.MES;
                        // nrow["Material Description"] = grp.Key.DESC;
                        // nrow["Qtd"] = grp.Key.QTD;
                        // nrow["Número de Referência"] = "";
                        // result.Rows.Add(nrow);
                        continue;
                    }

                    foreach (var rf in refs)
                    {
                        var nrow = result.NewRow();
                        nrow["No"] = runningNo++;
                        nrow["MES Code"] = grp.Key.MES;
                        nrow["Material Description"] = grp.Key.DESC;
                        nrow["Qtd"] = grp.Key.QTD;
                        nrow["Número de Referência"] = rf;
                        result.Rows.Add(nrow);
                    }
                }
            }

            return result;
        }

        // == 7) 최종 컬럼 순서/표기 확정 ==
        private static DataTable ReorderAndRename(DataTable dt)
        {
            // 이미 표준 컬럼명으로 만들었으므로 그대로 반환
            // (추가로 표시 포맷/정렬 등은 UI단 GridStyles에서)
            return dt;
        }

        // == 유틸 ==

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

        private static string[] SplitRefs(string refs)
        {
            if (string.IsNullOrWhiteSpace(refs)) return Array.Empty<string>();
            // 콤마 기준, 공백 제거
            return refs.Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries)
                       .Select(s => s.Trim())
                       .Where(s => s.Length > 0)
                       .ToArray();
        }

        private static bool IsNullOrWhite(object o)
            => o == null || string.IsNullOrWhiteSpace(Convert.ToString(o));

        // 헤더 매핑 정보
        private sealed class HeaderMap
        {
            public int HeaderRowIndex { get; set; }
            public int No { get; set; }
            public int MesCode { get; set; }
            public int MaterialDescription { get; set; }
            public int Qtd { get; set; }
            public int NumeroReferencia { get; set; }
        }
    }

    internal static class DataRowExt
    {
        public static string SafeString(this DataRow r, int colIndex)
        {
            if (colIndex < 0 || colIndex >= r.Table.Columns.Count) return string.Empty;
            var v = r[colIndex];
            return v == null ? "" : Convert.ToString(v)?.Trim() ?? "";
        }
        public static int SafeInt(this DataRow r, int colIndex)
        {
            var s = r.SafeString(colIndex);
            if (int.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, out int n))
                return n;
            return 0;
        }
    }
}
