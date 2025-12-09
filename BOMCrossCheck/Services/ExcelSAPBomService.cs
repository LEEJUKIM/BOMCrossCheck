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
    public static class ExcelSAPBomService
    {
        // 요구되는 5개 헤더의 “정규화 키” (악센트 제거/공백 무시/케이스 무시)
        private static readonly string[] RequiredHeaders =
        {
            "observacao2",
            "descricao",
            "modanalise",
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
                var ext = Path.GetExtension(path).ToLowerInvariant();
                string provider = "Provider=Microsoft.ACE.OLEDB.12.0;";
                string props = "Excel 12.0 Xml;HDR=NO;IMEX=1";
                if (ext == ".xls") props = "Excel 8.0;HDR=NO;IMEX=1";

                var connStr = provider + "Data Source=" + path + ";Extended Properties=\"" + props + "\";";

                using (var conn = new OleDbConnection(connStr))
                {
                    conn.Open();

                    var schema = conn.GetOleDbSchemaTable(OleDbSchemaGuid.Tables, null);
                    if (schema == null || schema.Rows.Count == 0)
                        throw new InvalidOperationException("No schema rows returned.");

                    // 후보 이름 수집 및 정규화
                    var candidates = new List<string>();
                    foreach (DataRow r in schema.Rows)
                    {
                        var type = r.Field<string>("TABLE_TYPE");
                        if (!string.Equals(type, "TABLE", StringComparison.OrdinalIgnoreCase))
                            continue;

                        var rawName = r.Field<string>("TABLE_NAME");
                        if (string.IsNullOrEmpty(rawName))
                            continue;

                        var n = NormalizeTableName(rawName);
                        if (string.IsNullOrEmpty(n))
                            continue;

                        if (IsNameDefinedRange(n))
                            continue;

                        candidates.Add(n);
                    }

                    // 워크시트만 필터 ($ 또는 $' 으로 끝나는 케이스까지 포함)
                    string firstSheet = null;
                    foreach (var n in candidates)
                    {
                        // 어떤 환경에선 "Sheet1$'" 같은 꼬리 따옴표가 남아있을 수 있음
                        var nn = n.EndsWith("'") ? n.TrimEnd('\'') : n;
                        if (nn.EndsWith("$"))
                        {
                            firstSheet = nn;
                            break;
                        }
                    }

                    if (firstSheet == null)
                        throw new InvalidOperationException("No visible worksheet found.");

                    // 쿼리용 이스케이프
                    var sheetSqlName = firstSheet.Replace("'", "''");

                    using (var cmd = new OleDbCommand("SELECT * FROM [" + sheetSqlName + "]", conn))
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
                return null; // 실패 시 Interop 등 폴백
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
                int idxObs2 = Array.FindIndex(normCells, s => s == "observacao2");
                int idxDesc = Array.FindIndex(normCells, s => s == "descricao");
                int idxModAna = Array.FindIndex(normCells, s => s == "modanalise");

                if (idxObs2 >= 0 && idxDesc >= 0 && idxModAna >= 0 )
                {
                    return new HeaderMap
                    {
                        HeaderRowIndex = r,
                        Obs2 = idxObs2,
                        Desc = idxDesc,
                        Qty = idxModAna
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
            dt.Columns.Add("Observação 2", typeof(string));
            dt.Columns.Add("Descrição", typeof(string));
            dt.Columns.Add("Mod. análise", typeof(string));

            foreach (DataRow r in body.Rows)
            {
                var obs2 = r.SafeString(map.Obs2);
                var desc = r.SafeString(map.Desc);
                var qty = r.SafeString(map.Qty);
            
                    // 완전 빈 행은 skip
                    if (string.IsNullOrWhiteSpace(obs2) &&
                        string.IsNullOrWhiteSpace(desc) &&
                        string.IsNullOrWhiteSpace(qty.ToString()))

                        continue;

                var row = dt.NewRow();
                row["Observação 2"] = obs2;
                row["Descrição"] = desc;
                row["Mod. análise"] = qty;
                dt.Rows.Add(row);
            }
            return dt;
        }

        // == 6) “Número de Referência” 펼치기 ==
        private static DataTable ExpandReferenceRows(DataTable src)
        {
            var result = new DataTable();
            
            result.Columns.Add("Observação 2", typeof(string));
            result.Columns.Add("Descrição", typeof(string));
            result.Columns.Add("Mod. análise", typeof(string));

            // 그룹별 No를 다시 1부터 부여 (예시 요구사항과 동일)
            foreach (var grp in src.AsEnumerable()
                                   .GroupBy(r => new
                                   {
                                       OBS2 = r.Field<string>("Observação 2") ?? "",
                                       DESC = r.Field<string>("Descrição") ?? "",
                                       MODANA = r.Field<string>("Mod. análise") ?? ""
                                   }))
            {
                foreach (var r in grp)
                {
                    var refs = SplitRefs(r.Field<string>("Observação 2"));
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
                        nrow["Observação 2"] = grp.Key.OBS2;
                        nrow["Descrição"] = grp.Key.DESC;
                        nrow["Mod. análise"] = grp.Key.MODANA;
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
            public int Desc { get; set; }
            public int Qty { get; set; }
            public int Obs2 { get; set; }
        }

        private static string NormalizeTableName(string name)
        {
            if (string.IsNullOrEmpty(name)) return null;

            var s = name.Trim();

            // 앞뒤 작은따옴표 제거
            if (s.Length >= 2 && s[0] == '\'' && s[s.Length - 1] == '\'')
                s = s.Substring(1, s.Length - 2);

            // 드문 케이스: 뒤쪽에 남는 공백/제어문자 정리
            s = s.TrimEnd(' ', '\t', '\r', '\n', '\0', (char)0xFEFF, (char)0x200B);

            return s;
        }

        private static bool IsNameDefinedRange(string n)
        {
            if (string.IsNullOrEmpty(n)) return false;
            // 이름정의(네임드 레인지) 패턴들 제외
            return n.IndexOf("_xlnm#", StringComparison.OrdinalIgnoreCase) >= 0
                || n.IndexOf("Print_Area", StringComparison.OrdinalIgnoreCase) >= 0
                || n.IndexOf("FilterDatabase", StringComparison.OrdinalIgnoreCase) >= 0;
        }
    }
}
