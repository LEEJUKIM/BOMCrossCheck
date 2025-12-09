using System;
using System.Data;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace BOMCrossCheck.Services
{
    public static class BomMESExtractor
    {
        // 1) 표준 출력 컬럼명
        private static readonly string ColItemName = "Item Name";
        private static readonly string ColPartNumber = "자재번호";
        private static readonly string ColQty = "Qty";
        private static readonly string ColUnit = "Unit";
        private static readonly string ColRefNumber = "Refernce Number";
        private static readonly string ColComment = "Comment";

        // 2) 헤더 키 후보(오타/동의어 수용, 모두 Normalize() 후 비교)
        private static readonly string[][] HeaderAliases =
        {
        new[] { "itemname", "item", "name" },               // Item Name
        new[] { "자재번호", "materialcode", "matcode", "materialno", "materialnumber" }, // 자재번호
        new[] { "qty", "quantity", "qtd" },                 // Qty
        new[] { "unit", "un", "ea" },                       // Unit
        new[] { "referencenumber", "referncenumber", "referncenumber", "reference", "refnumber", "refno", "referncenumber" }, // Reference Number (오타 포함)
        new[] { "comment", "remarks", "obs", "observation" } // Comment
    };

        public static DataTable ExtractBomTable(DataTable raw)
        {
            if (raw == null || raw.Rows.Count == 0)
                throw new InvalidOperationException("Empty sheet.");

            // --- 1) 헤더 행 탐색 ---
            int headerRow = -1;
            int[] colIndex = new int[HeaderAliases.Length];
            for (int i = 0; i < colIndex.Length; i++) colIndex[i] = -1;

            for (int r = 0; r < raw.Rows.Count; r++)
            {
                var normalizedRow = new string[raw.Columns.Count];
                for (int c = 0; c < raw.Columns.Count; c++)
                    normalizedRow[c] = Normalize(Convert.ToString(raw.Rows[r][c]));

                // 각 타깃 헤더가 어느 컬럼에 있는지 찾기
                bool allFound = true;
                for (int k = 0; k < HeaderAliases.Length; k++)
                {
                    if (colIndex[k] >= 0) continue; // 이미 찾음

                    int foundAt = -1;
                    for (int c = 0; c < normalizedRow.Length; c++)
                    {
                        var cell = normalizedRow[c];
                        if (string.IsNullOrEmpty(cell)) continue;

                        // 완전일치 우선, 포함 일치 보조
                        if (HeaderAliases[k].Any(alias => cell == alias || cell.Contains(alias)))
                        {
                            foundAt = c;
                            break;
                        }
                    }
                    colIndex[k] = foundAt;
                }

                allFound = colIndex.All(x => x >= 0);
                if (allFound)
                {
                    headerRow = r;
                    break;
                }
            }

            if (headerRow < 0)
                throw new InvalidOperationException("Header row not found.");

            // --- 2) 결과 테이블 스키마
            var result = new DataTable();
            result.Columns.Add(ColItemName, typeof(string));
            result.Columns.Add(ColPartNumber, typeof(string));
            result.Columns.Add(ColQty, typeof(string));
            result.Columns.Add(ColUnit, typeof(string));
            result.Columns.Add(ColRefNumber, typeof(string));
            result.Columns.Add(ColComment, typeof(string));

            // --- 3) 헤더 바로 아래부터 끝까지 스캔하여 투영 ---
            for (int r = headerRow + 1; r < raw.Rows.Count; r++)
            {
                var src = raw.Rows[r];

                // 전부 빈 줄이면 패스
                bool allEmpty = true;
                for (int c = 0; c < raw.Columns.Count; c++)
                {
                    var s = SafeString(src, c);
                    if (!string.IsNullOrWhiteSpace(s)) { allEmpty = false; break; }
                }
                if (allEmpty) continue;

                // 필요 컬럼만 뽑기
                var row = result.NewRow();
                row[ColItemName] = SafeString(src, colIndex[0]);
                row[ColPartNumber] = SafeString(src, colIndex[1]);
                row[ColQty] = SafeString(src, colIndex[2]);
                row[ColUnit] = SafeString(src, colIndex[3]);
                row[ColRefNumber] = SafeString(src, colIndex[4]); // 스샷의 "Refernce Number"도 매칭됨
                row[ColComment] = SafeString(src, colIndex[5]);

                // 완전 빈 행은 스킵
                if (IsAllEmpty(row)) continue;

                result.Rows.Add(row);
            }

            return result;
        }

        // --- 유틸리티들 ---

        private static string SafeString(DataRow r, int col)
        {
            if (r == null || col < 0 || col >= r.Table.Columns.Count) return string.Empty;
            var v = r[col];
            return v == null ? "" : Convert.ToString(v).Trim();
        }

        private static bool IsAllEmpty(DataRow r)
        {
            foreach (var obj in r.ItemArray)
            {
                var s = obj == null ? "" : Convert.ToString(obj);
                if (!string.IsNullOrWhiteSpace(s)) return false;
            }
            return true;
        }

        // 악센트 제거 + 공백/구두점 제거 + 소문자
        private static string Normalize(string s)
        {
            if (string.IsNullOrWhiteSpace(s)) return "";
            s = s.Trim();

            // HTML 엔티티 제거 (예: 30u&quot; → 30u")
            s = s.Replace("&quot;", "\"");

            // 악센트 제거
            var formD = s.Normalize(NormalizationForm.FormD);
            var sb = new StringBuilder(formD.Length);
            foreach (var ch in formD)
            {
                var uc = CharUnicodeInfo.GetUnicodeCategory(ch);
                if (uc != UnicodeCategory.NonSpacingMark) sb.Append(ch);
            }
            var noAccent = sb.ToString().Normalize(NormalizationForm.FormC);

            // 공백/구두점/기호 제거, 소문자
            var compact = Regex.Replace(noAccent, @"[\s\p{P}\p{S}]+", "");
            return compact.ToLowerInvariant();
        }
    }
}
