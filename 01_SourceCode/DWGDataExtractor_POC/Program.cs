using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using OfficeOpenXml;
using OfficeOpenXml.Style;
using System.Drawing;
using System.Drawing.Imaging;

namespace DWGDataExtractor_POC
{
    class Program
    {
        // 엑셀 24개 열 규격 데이터 바구니 설계 (공차 3개 열 추가)
        public class ExcelRowData
        {
            public string DrawingName { get; set; } = "";
            public string DataType { get; set; } = "";
            public string LayerName { get; set; } = "";
            public string ExtractedValue { get; set; } = "";
            public int Quantity { get; set; } = 1;
            public string ToleranceType { get; set; } = "없음"; // ⭐️ [추가] 공차유형 방
            public string ToleranceUpper { get; set; } = "";     // ⭐️ [추가] 공차 상한 방
            public string ToleranceLower { get; set; } = "";     // ⭐️ [추가] 공차 하한 방
            public byte[] FcfImageBytes { get; set; } = null;
            // 표제란 16개 속성
            public string Rev { get; set; } = "";
            public string Description { get; set; } = "";
            public string Design { get; set; } = "";
            public string Checked { get; set; } = "";
            public string Approved { get; set; } = "";
            public string Date { get; set; } = "";
            public string Mass { get; set; } = "";
            public string Material { get; set; } = "";
            public string HeatTreat { get; set; } = "";
            public string SurfaceFin { get; set; } = "";
            public string Specification { get; set; } = "";
            public string RefCode { get; set; } = "";
            public string PartNo { get; set; } = "";
            public string Tol { get; set; } = "";
            public string Scale { get; set; } = "";
            public string Unit { get; set; } = "";
        }

        // [정제 1] 일반 문자/치수용 캐드 서식 암호 초정밀 청소 장치
        private static string CleanMText(string text)
        {
            if (string.IsNullOrEmpty(text)) return "";

            text = Regex.Replace(text, @"\\S([^;^]+)\^([^;]*);", "$1/$2", RegexOptions.IgnoreCase);
            text = text.Replace(@"\P", "\n").Replace(@"\p", "\n");
            text = Regex.Replace(text, @"\\[fHQCASvWwTApOLK][^;]*;", "", RegexOptions.IgnoreCase);
            text = Regex.Replace(text, @"\\[fHQCASvWwTApOLK][0-9.]+", "", RegexOptions.IgnoreCase);
            text = text.Replace("{", "").Replace("}", "").Trim();

            return text;
        }

        // [정제 2] 기하공차 알파벳 -> 순수 기호 1:1 매핑 변환 장치
        private static string ConvertGDTCharacter(string sym)
        {
            if (string.IsNullOrEmpty(sym)) return "";
            switch (sym.Trim())
            {
                case "u": return "―";
                case "f": return "//";
                case "g": return "▱";
                case "b": return "⊥";
                case "a": return "∠";
                case "e": return "○";
                case "j": return "⌭";
                case "k": return "⌒";
                case "d": return "⌰";
                case "h": return "↗";
                case "i": return "⌱";
                default: return sym;
            }
        }

        // [정제 3] 기하공차 내부의 특수 기호 코드 포맷 치환 장치
        private static string CleanFCFValue(string text)
        {
            if (string.IsNullOrEmpty(text)) return "";
            text = text.Replace("%%c", "Ø").Replace("%%C", "Ø");
            text = text.Replace("%%m", "(M)").Replace("%%M", "(M)");
            text = text.Replace("%%l", "(L)").Replace("%%L", "(L)");
            text = text.Replace("%%s", "(S)").Replace("%%S", "(S)");
            return text.Trim();
        }

        // 거름망 장치: 뷰 라벨 및 축척 관련 텍스트 패턴 인지
        private static bool IsExcludedPattern(string text)
        {
            if (string.IsNullOrEmpty(text)) return true;
            string t = text.Trim();

            if (t.StartsWith("DETAIL", StringComparison.OrdinalIgnoreCase) ||
                t.StartsWith("SECTION", StringComparison.OrdinalIgnoreCase) ||
                t.StartsWith("VIEW", StringComparison.OrdinalIgnoreCase) ||
                t.StartsWith("AUX", StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }

            if (Regex.IsMatch(t, @"^\(\s*\d+(\.\d+)?\s*:\s*\d+(\.\d+)?\s*\)$"))
            {
                return true;
            }

            if (Regex.IsMatch(t, @"^\(\s*\)$"))
            {
                return true;
            }

            return false;
        }

        // 도면 표준에 맞춰 2단(다단) 기하공차 모양을 그대로 그려내는 그래픽 엔진
        private static byte[] DrawFCFImage(List<List<string>> fcfRows)
        {
            if (fcfRows == null || fcfRows.Count == 0) return null;

            try
            {
                int cellWidth = 65;
                int cellHeight = 28;

                int maxCols = 0;
                foreach (var r in fcfRows)
                {
                    if (r.Count > maxCols) maxCols = r.Count;
                }

                int totalWidth = cellWidth * maxCols;
                int totalHeight = cellHeight * fcfRows.Count;

                using (Bitmap bmp = new Bitmap(totalWidth + 2, totalHeight + 2))
                using (Graphics g = Graphics.FromImage(bmp))
                {
                    g.Clear(Color.White);

                    using (Pen blackPen = new Pen(Color.Black, 2))
                    using (Font font = new Font("Malgun Gothic", 11, FontStyle.Bold))
                    using (Brush blackBrush = new SolidBrush(Color.Black))
                    {
                        for (int r = 0; r < fcfRows.Count; r++)
                        {
                            int yStart = r * cellHeight;
                            int rowWidth = cellWidth * fcfRows[r].Count;

                            g.DrawRectangle(blackPen, 0, yStart, rowWidth, cellHeight);

                            for (int c = 0; c < fcfRows[r].Count; c++)
                            {
                                int xStart = c * cellWidth;
                                if (c > 0)
                                {
                                    g.DrawLine(blackPen, xStart, yStart, xStart, yStart + cellHeight);
                                }

                                string txt = fcfRows[r][c];
                                SizeF textSize = g.MeasureString(txt, font);
                                float xPos = xStart + (cellWidth - textSize.Width) / 2;
                                float yPos = yStart + (cellHeight - textSize.Height) / 2;

                                g.DrawString(txt, font, blackBrush, xPos, yPos);
                            }
                        }
                    }

                    using (MemoryStream ms = new MemoryStream())
                    {
                        bmp.Save(ms, ImageFormat.Png);
                        return ms.ToArray();
                    }
                }
            }
            catch { return null; }
        }

        [STAThread]
        static void Main(string[] args)
        {
            string dwgPath = @"C:\Users\SHKANG\Desktop\260210_도면 SAMPLE\260107-SDSP-002-01.dwg";

            Console.WriteLine("==============================================");
            Console.WriteLine(" DWG 데이터 추출 POC (치수 스타일 공차 분리 추출판)");
            Console.WriteLine("==============================================");
            Console.WriteLine("대상 파일: " + dwgPath);
            Console.WriteLine();

            if (!File.Exists(dwgPath))
            {
                Console.WriteLine("[오류] 파일을 찾을 수 없습니다.");
                Console.ReadKey();
                return;
            }

            MessageFilter.Register();

            dynamic acadApp = null;
            dynamic dbxDoc = null;

            string excelOutputPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Desktop),
                "도면추출결과_" + DateTime.Now.ToString("yyyyMMdd_HHmmss") + ".xlsx");

            Console.WriteLine(">> [안내] 엑셀 파일이 저장될 컴퓨터 내부 경로: " + excelOutputPath);

            try
            {
                Console.WriteLine(">> 1. 백그라운드 AutoCAD 투명 일꾼 호출 중...");
                Type acadType = Type.GetTypeFromProgID("AutoCAD.Application.24.3")
                             ?? Type.GetTypeFromProgID("AutoCAD.Application.24")
                             ?? Type.GetTypeFromProgID("AutoCAD.Application");

                if (acadType == null)
                {
                    Console.WriteLine("[오류] AutoCAD가 설치되어 있지 않습니다.");
                    return;
                }

                acadApp = Activator.CreateInstance(acadType);
                acadApp.Visible = false;

                Console.WriteLine(">> 2. 초고속 ObjectDBX 엔진 연결 및 도면 로드 중...");
                try { dbxDoc = acadApp.GetInterfaceObject("ObjectDBX.AxDbDocument.24.3"); }
                catch
                {
                    try { dbxDoc = acadApp.GetInterfaceObject("ObjectDBX.AxDbDocument.24"); }
                    catch { dbxDoc = acadApp.GetInterfaceObject("ObjectDBX.AxDbDocument"); }
                }

                dbxDoc.Open(dwgPath);
                Console.WriteLine("[성공] 도면 파일 로드 완벽 성공!\n");

                Thread.Sleep(1000);

                List<ExcelRowData> masterRows = new List<ExcelRowData>();
                string drawingName = Path.GetFileName(dwgPath);

                string tRev = "", tDesc = "", tDesign = "", tChecked = "", tApproved = "", tDate = "", tMass = "", tMat = "";
                string tHeat = "", tSurf = "", tSpec = "", tRef = "", tPartNo = "", tTol = "", tScale = "", tUnit = "";

                Console.WriteLine(">> 3. [1단계 패스] 표제란 속성 정보 사전 수집 중...");
                foreach (dynamic ent in dbxDoc.ModelSpace)
                {
                    try
                    {
                        if (ent.ObjectName == "AcDbBlockReference" && ent.HasAttributes)
                        {
                            var attrs = ent.GetAttributes();
                            foreach (dynamic attr in attrs)
                            {
                                string tag = attr.TagString;
                                string val = attr.TextString;

                                if (tag == "Rev") tRev = val;
                                else if (tag == "Description") tDesc = val;
                                else if (tag == "Design") tDesign = val;
                                else if (tag == "Checked") tChecked = val;
                                else if (tag == "Approved") tApproved = val;
                                else if (tag == "작성_날짜") tDate = val;
                                else if (tag.Contains("질량")) tMass = val;
                                else if (tag == "MATERIAL") tMat = val;
                                else if (tag == "HeatTreat") tHeat = val;
                                else if (tag == "SurfaceFin") tSurf = val;
                                else if (tag == "Specification") tSpec = val;
                                else if (tag == "Ref_Code") tRef = val;
                                else if (tag == "부품_번호") tPartNo = val;
                                else if (tag == "Tol") tTol = val;
                                else if (tag == "초기_뷰_축척") tScale = val;
                                else if (tag == "Unit") tUnit = val;
                            }
                        }
                    }
                    catch { }
                }

                Console.WriteLine(">> 4. [2단계 패스] 치수/텍스트/기하공차 일괄 취합 및 무결성 필터링 중...");
                foreach (dynamic ent in dbxDoc.ModelSpace)
                {
                    try
                    {
                        string layer = "";
                        try { layer = ent.Layer; } catch { }

                        // ⭐️ [버그 완벽 퇴치] 레이어명에 띄어쓰기가 있어도 강제로 싹 붙여서 완벽 필터링
                        string cleanLayer = string.IsNullOrEmpty(layer) ? "" : layer.Replace(" ", "").Trim();
                        if (cleanLayer == "0" ||
                            cleanLayer.Contains("각인텍스트") ||
                            cleanLayer.Contains("단면선") ||
                            cleanLayer.Contains("상세경계"))
                        {
                            continue;
                        }

                        string objName = ent.ObjectName;
                        ExcelRowData row = new ExcelRowData
                        {
                            DrawingName = drawingName,
                            Rev = tRev,
                            Description = tDesc,
                            Design = tDesign,
                            Checked = tChecked,
                            Approved = tApproved,
                            Date = tDate,
                            Mass = tMass,
                            Material = tMat,
                            HeatTreat = tHeat,
                            SurfaceFin = tSurf,
                            Specification = tSpec,
                            RefCode = tRef,
                            PartNo = tPartNo,
                            Tol = tTol,
                            Scale = tScale,
                            Unit = tUnit
                        };

                        if (objName.Contains("Dimension"))
                        {
                            row.DataType = "치수";
                            row.LayerName = layer;
                            string textOverride = ent.TextOverride;
                            double measurement = ent.Measurement;

                            string rawValue = string.IsNullOrEmpty(textOverride)
                                ? measurement.ToString("0.##")
                                : textOverride.Replace("<>", measurement.ToString("0.##"));

                            row.ExtractedValue = CleanMText(rawValue);

                            // ⭐️ [추가 요구사항] 치수 스타일 내부에 숨겨진 공차 속성방 열어서 추출하기
                            int tolDisplay = 0;
                            try { tolDisplay = ent.ToleranceDisplay; } catch { }

                            if (tolDisplay > 0)
                            {
                                try { row.ToleranceUpper = ent.ToleranceUpperLimit.ToString("0.##"); } catch { }
                                try { row.ToleranceLower = ent.ToleranceLowerLimit.ToString("0.##"); } catch { }

                                switch (tolDisplay)
                                {
                                    case 1: row.ToleranceType = "대칭"; break;
                                    case 2: row.ToleranceType = "편차"; break;
                                    case 3: row.ToleranceType = "한계"; break;
                                    case 4: row.ToleranceType = "기준"; break;
                                    default: row.ToleranceType = "기타"; break;
                                }
                            }

                            if (!IsExcludedPattern(row.ExtractedValue)) masterRows.Add(row);
                        }
                        else if (objName == "AcDbText" || objName == "AcDbMText")
                        {
                            row.DataType = "텍스트";
                            row.LayerName = layer;
                            row.ExtractedValue = CleanMText(ent.TextString);

                            if (!IsExcludedPattern(row.ExtractedValue)) masterRows.Add(row);
                        }
                        else if (objName.Contains("Fcf") || objName.Contains("Tolerance") || objName.Contains("Symb") || objName.Contains("Leader") || objName == "AcDbBlockReference")
                        {
                            bool hasAttrs = false;
                            try { hasAttrs = ent.HasAttributes; } catch { }
                            if (hasAttrs) continue;

                            string rawFcf = "";
                            List<Tuple<double, double, string>> textList = new List<Tuple<double, double, string>>();

                            try { rawFcf = ent.TextString; } catch { }

                            try
                            {
                                dynamic explodedObjs = ent.Explode();
                                foreach (dynamic exObj in explodedObjs)
                                {
                                    string exObjName = "";
                                    try { exObjName = exObj.ObjectName; } catch { }

                                    if (exObjName.Contains("Text"))
                                    {
                                        double x = 0, y = 0;
                                        try { x = exObj.InsertionPoint[0]; y = exObj.InsertionPoint[1]; } catch { }
                                        string txt = "";
                                        try { txt = exObj.TextString; } catch { }

                                        if (!string.IsNullOrEmpty(txt)) textList.Add(new Tuple<double, double, string>(x, y, txt));
                                    }
                                }
                            }
                            catch { }

                            if (textList.Count > 0)
                            {
                                bool isFcf = objName.Contains("Fcf") || objName.Contains("Tolerance")
                                          || layer.Contains("기호") || layer.Contains("공차") || layer.Contains("ISO");

                                if (isFcf)
                                {
                                    row.DataType = "기하공차";
                                    row.LayerName = layer;

                                    textList.Sort((a, b) => {
                                        if (Math.Abs(a.Item2 - b.Item2) > 12.0) return b.Item2.CompareTo(a.Item2);
                                        return a.Item1.CompareTo(b.Item1);
                                    });

                                    List<List<string>> fcf2DStructure = new List<List<string>>();
                                    List<string> currentRow = new List<string>();
                                    double currentY = double.NaN;
                                    List<string> flatAllParts = new List<string>();

                                    foreach (var item in textList)
                                    {
                                        string txt = ConvertGDTCharacter(item.Item3);
                                        txt = CleanFCFValue(txt);
                                        if (string.IsNullOrEmpty(txt)) continue;

                                        flatAllParts.Add(txt);

                                        if (double.IsNaN(currentY))
                                        {
                                            currentY = item.Item2;
                                            currentRow.Add(txt);
                                        }
                                        else if (Math.Abs(item.Item2 - currentY) < 12.0)
                                        {
                                            currentRow.Add(txt);
                                        }
                                        else
                                        {
                                            fcf2DStructure.Add(currentRow);
                                            currentRow = new List<string> { txt };
                                            currentY = item.Item2;
                                        }
                                    }
                                    if (currentRow.Count > 0) fcf2DStructure.Add(currentRow);

                                    row.ExtractedValue = string.Join(" | ", flatAllParts);
                                    row.FcfImageBytes = DrawFCFImage(fcf2DStructure);

                                    if (!string.IsNullOrEmpty(row.ExtractedValue)) masterRows.Add(row);
                                }
                            }
                        }
                    }
                    catch { }
                }

                // 추출값이 100% 동일한 항목 중복 제거 및 수량 통합
                List<ExcelRowData> groupedRows = new List<ExcelRowData>();
                Dictionary<string, ExcelRowData> uniqueFilterMap = new Dictionary<string, ExcelRowData>();

                foreach (var row in masterRows)
                {
                    if (string.IsNullOrEmpty(row.ExtractedValue)) continue;
                    string key = row.ExtractedValue.Trim();

                    if (uniqueFilterMap.ContainsKey(key))
                    {
                        uniqueFilterMap[key].Quantity++;
                    }
                    else
                    {
                        row.Quantity = 1;
                        uniqueFilterMap[key] = row;
                        groupedRows.Add(row);
                    }
                }

                Console.WriteLine(">> 5. EPPlus 엔진 구동 및 다단 그래픽 엑셀 자동화 적용 중...");

                // ⭐️ [라이선스 에러 완벽 봉쇄 고정]
                ExcelPackage.License.SetNonCommercialPersonal("개인사용자");

                using (ExcelPackage package = new ExcelPackage(new FileInfo(excelOutputPath)))
                {
                    ExcelWorksheet ws = package.Workbook.Worksheets.Add("마스터");

                    // ⭐️ [요구사항 반영] 수량열 오른쪽에 공차유형, 상한, 하한 3개 열 배정 완료 (총 24개 열)
                    string[] headers = {
                        "도면명", "유형", "레이어", "추출값", "수량", "공차유형", "공차 상한", "공차 하한",
                        "Rev", "Description", "Design", "Checked", "Approved", "작성_날짜", "질량",
                        "MATERIAL", "HeatTreat", "SurfaceFin", "Specification", "Ref_Code", "부품_번호", "Tol", "초기_뷰_축척", "Unit"
                    };

                    for (int c = 0; c < headers.Length; c++)
                    {
                        ws.Cells[1, c + 1].Value = headers[c];
                        ws.Cells[1, c + 1].Style.Font.Bold = true;
                    }

                    int rIdx = 2;
                    foreach (var r in groupedRows)
                    {
                        ws.Cells[rIdx, 1].Value = r.DrawingName;
                        ws.Cells[rIdx, 2].Value = r.DataType;
                        ws.Cells[rIdx, 3].Value = r.LayerName;
                        ws.Cells[rIdx, 4].Value = r.ExtractedValue;
                        ws.Cells[rIdx, 5].Value = r.Quantity;
                        ws.Cells[rIdx, 6].Value = r.ToleranceType;  // ⭐️ 신규 셀 매핑
                        ws.Cells[rIdx, 7].Value = r.ToleranceUpper; // ⭐️ 신규 셀 매핑
                        ws.Cells[rIdx, 8].Value = r.ToleranceLower; // ⭐️ 신규 셀 매핑

                        if (r.DataType == "기하공차" && r.FcfImageBytes != null)
                        {
                            ws.Cells[rIdx, 4].Value = "";
                            using (MemoryStream imageStream = new MemoryStream(r.FcfImageBytes))
                            {
                                var picture = ws.Drawings.AddPicture($"FCF_IMG_{rIdx}", imageStream);
                                picture.SetPosition(rIdx - 1, 3, 3, 5);
                            }
                            ws.Row(rIdx).Height = 48;
                        }
                        else
                        {
                            ws.Row(rIdx).Height = 22;
                        }

                        ws.Cells[rIdx, 9].Value = r.Rev;
                        ws.Cells[rIdx, 10].Value = r.Description;
                        ws.Cells[rIdx, 11].Value = r.Design;
                        ws.Cells[rIdx, 12].Value = r.Checked;
                        ws.Cells[rIdx, 13].Value = r.Approved;
                        ws.Cells[rIdx, 14].Value = r.Date;
                        ws.Cells[rIdx, 15].Value = r.Mass;
                        ws.Cells[rIdx, 16].Value = r.Material;
                        ws.Cells[rIdx, 17].Value = r.HeatTreat;
                        ws.Cells[rIdx, 18].Value = r.SurfaceFin;
                        ws.Cells[rIdx, 19].Value = r.Specification;
                        ws.Cells[rIdx, 20].Value = r.RefCode;
                        ws.Cells[rIdx, 21].Value = r.PartNo;
                        ws.Cells[rIdx, 22].Value = r.Tol;
                        ws.Cells[rIdx, 23].Value = r.Scale;
                        ws.Cells[rIdx, 24].Value = r.Unit;
                        rIdx++;
                    }

                    int totalRows = rIdx - 1;
                    if (totalRows >= 1)
                    {
                        // ⭐️ 총 24개 열 전체 범위 상하 가운데 정렬 적용
                        ws.Cells[1, 1, totalRows, 24].Style.VerticalAlignment = ExcelVerticalAlignment.Center;
                        ws.Cells[ws.Dimension.Address].AutoFitColumns();

                        ws.Column(4).Width = 45;
                        ws.Column(4).Style.WrapText = true;
                    }

                    package.Save();
                }

                Console.WriteLine($"\n[최종 대성공] 엑셀 마스터 시트 저장이 완벽히 완료되었습니다!");
                Console.WriteLine("생성된 파일 위치: " + excelOutputPath);

                if (File.Exists(excelOutputPath))
                {
                    System.Diagnostics.Process.Start("explorer.exe", $"/select,\"{excelOutputPath}\"");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("\n[오류 발생] " + ex.Message);
            }
            finally
            {
                Console.WriteLine("\n>> [종료 프로세스] 오토캐드 엔진 메모리 해제 및 좀비 킬 처리를 진행합니다...");
                if (dbxDoc != null) { Marshal.FinalReleaseComObject(dbxDoc); dbxDoc = null; }

                GC.Collect(); GC.WaitForPendingFinalizers();
                GC.Collect(); GC.WaitForPendingFinalizers();

                if (acadApp != null) { try { acadApp.Quit(); } catch { } Marshal.FinalReleaseComObject(acadApp); acadApp = null; }
                MessageFilter.Revoke();
                Console.WriteLine(">> [완료] 백그라운드 오토캐드가 깨끗이 소멸되었습니다.");
            }

            Console.WriteLine("\n==============================================");
            Console.WriteLine(" 테스트 완료! 아무 키나 누르면 종료됩니다.");
            Console.WriteLine("==============================================");
            Console.ReadKey();
        }

        public class MessageFilter : IOleMessageFilter
        {
            public static void Register() { IOleMessageFilter nF = new MessageFilter(); IOleMessageFilter oF = null; CoRegisterMessageFilter(nF, out oF); }
            public static void Revoke() { IOleMessageFilter oF = null; CoRegisterMessageFilter(null, out oF); }
            int IOleMessageFilter.HandleInComingCall(int dCT, IntPtr hTK, int dTC, IntPtr lII) { return 0; }
            int IOleMessageFilter.RetryRejectedCall(IntPtr hTC, int dTC, int dRT) { if (dRT == 2) return 99; return -1; }
            int IOleMessageFilter.MessagePending(IntPtr hTC, int dTC, int dPT) { return 2; }
            [DllImport("Ole32.dll")] private static extern int CoRegisterMessageFilter(IOleMessageFilter nF, out IOleMessageFilter oF);
        }

        [ComImport(), Guid("00000016-0000-0000-C000-000000000046"), InterfaceTypeAttribute(ComInterfaceType.InterfaceIsIUnknown)]
        interface IOleMessageFilter
        {
            [PreserveSig] int HandleInComingCall(int dCT, IntPtr hTK, int dTC, IntPtr lII);
            [PreserveSig] int RetryRejectedCall(IntPtr hTC, int dTC, int dRT);
            [PreserveSig] int MessagePending(IntPtr hTC, int dTC, int dPT);
        }
    }
}