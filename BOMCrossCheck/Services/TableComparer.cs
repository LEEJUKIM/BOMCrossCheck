using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;

namespace BOMCrossCheck
{
    public static class TableComparer
    {
        // 외부에서 호출하는 메서드
        // 반환: mismatch 테이블
        // out: passCount / failCount / totalCount
        public static DataTable BuildMismatchTable(
            DataTable original,
            DataTable sap,
            DataTable mes,
            DataTable smt,
            out int passCount,
            out int failCount,
            out int totalCount)
        {
            var dict = new Dictionary<string, PartCount>(StringComparer.OrdinalIgnoreCase);

            // 1) Original : "MES Code" 기준으로 행 개수
            if (original != null && original.Columns.Contains("MES Code"))
            {
                foreach (DataRow row in original.Rows)
                {
                    var code = row["MES Code"]?.ToString();
                    AddOrUpdate(dict, code, pc => pc.Original++);
                }
            }

            // 2) SAP : "Observacao 2" 기준, "Mod. Analise" 값이 수량 (없으면 1로 취급)
            if (sap != null && sap.Columns.Contains("Observação 2"))
            {
                foreach (DataRow row in sap.Rows)
                {
                    var code = row["Observação 2"]?.ToString();
                    int qty = 0;

                    if (sap.Columns.Contains("Mod. análise"))
                    {
                        int.TryParse(Convert.ToString(row["Mod. análise"]), out qty);
                    }
                    if (qty <= 0) qty = 1;

                    int q = qty;
                    AddOrUpdate(dict, code, pc => pc.Sap += q);
                }
            }

            // 3) MES : "자재번호" 기준으로 행 개수
            if (mes != null && mes.Columns.Contains("자재번호"))
            {
                foreach (DataRow row in mes.Rows)
                {
                    var code = row["자재번호"]?.ToString();
                    AddOrUpdate(dict, code, pc => pc.Mes++);
                }
            }

            // 4) SMT : "Part Number" 기준으로 행 개수
            if (smt != null && smt.Columns.Contains("Part Number"))
            {
                foreach (DataRow row in smt.Rows)
                {
                    var code = row["Part Number"]?.ToString();
                    AddOrUpdate(dict, code, pc => pc.Smt++);
                }
            }

            // ─────────────────────────────
            // 결과 테이블 (Mismatches)
            // ─────────────────────────────
            var outTable = new DataTable("Mismatches");
            outTable.Columns.Add("No", typeof(int));
            outTable.Columns.Add("Code", typeof(string));
            outTable.Columns.Add("Original Cnt", typeof(int));
            outTable.Columns.Add("SAP Cnt", typeof(int));
            outTable.Columns.Add("MES Cnt", typeof(int));
            outTable.Columns.Add("SMT Cnt", typeof(int));

            int no = 1;
            int mismatches = 0;

            foreach (var kvp in dict)
            {
                var code = kvp.Key;
                var pc = kvp.Value;

                // 네 군데 모두 0인 항목은 의미 없으니 스킵
                if (pc.Original == 0 && pc.Sap == 0 && pc.Mes == 0 && pc.Smt == 0)
                    continue;

                bool allEqual =
                    pc.Original == pc.Sap &&
                    pc.Sap == pc.Mes &&
                    pc.Mes == pc.Smt;

                if (allEqual)
                    continue;   // PASS 인 코드는 mismatch 테이블에 넣지 않음

                mismatches++;

                // 상태 메시지 구성
                string status;
                var missing = new List<string>();
                if (pc.Original == 0) missing.Add("Original");
                if (pc.Sap == 0) missing.Add("SAP");
                if (pc.Mes == 0) missing.Add("MES");
                if (pc.Smt == 0) missing.Add("SMT");

                if (missing.Count > 0)
                {
                    status = "Missing in " + string.Join("/", missing);
                }
                else
                {
                    status = $"Count mismatch (Orig={pc.Original}, SAP={pc.Sap}, MES={pc.Mes}, SMT={pc.Smt})";
                }

                var row = outTable.NewRow();
                row["No"] = no++;
                row["Code"] = code;
                row["Original Cnt"] = pc.Original;
                row["SAP Cnt"] = pc.Sap;
                row["MES Cnt"] = pc.Mes;
                row["SMT Cnt"] = pc.Smt;
                outTable.Rows.Add(row);
            }

            totalCount = dict.Count;     // 코드 개수
            failCount = mismatches;     // mismatch 코드 개수
            passCount = totalCount - failCount;

            // 모두 PASS → ALLPASS 테이블
            if (failCount == 0)
            {
                var pass = new DataTable("ALLPASS");
                pass.Columns.Add("Result", typeof(string));
                pass.Rows.Add("ALL PASS");
                return pass;
            }

            return outTable;
        }

        // ──────────────────────
        // Helper
        // ──────────────────────
        private sealed class PartCount
        {
            public int Original;
            public int Sap;
            public int Mes;
            public int Smt;
        }

        private static void AddOrUpdate(
            Dictionary<string, PartCount> dict,
            string code,
            Action<PartCount> updater)
        {
            if (string.IsNullOrWhiteSpace(code))
                return;

            code = code.Trim();

            PartCount pc;
            if (!dict.TryGetValue(code, out pc))
            {
                pc = new PartCount();
                dict[code] = pc;
            }

            updater(pc);
        }
    }
}
