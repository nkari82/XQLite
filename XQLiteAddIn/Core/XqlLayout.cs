using System;
using System.Collections.Generic;
using Excel = Microsoft.Office.Interop.Excel;

namespace XQLite.AddIn
{
    /// <summary>
    /// 시트 내 메타 헤더의 레이아웃을 표현하는 구조.
    /// - HeaderRow: 헤더가 위치한 Excel 행 (1-based)
    /// - Segments: A3:C3, F3:H3 와 같은 여러 구간을 하나의 헤더로 취급
    /// - 논리 컬럼 인덱스는 모든 세그먼트를 좌→우로 펼친 순서로 0..N-1
    /// </summary>
    internal sealed class XqlHeaderLayout
    {
        public int HeaderRow { get; }
        public IReadOnlyList<HeaderSegment> Segments { get; }

        /// <summary>
        /// 헤더 구간 중 가장 왼쪽 컬럼 (키 포맷에서 기준 Col 로 사용).
        /// </summary>
        public int FirstHeaderCol => Segments.Count == 0 ? 1 : Segments[0].StartCol;

        public XqlHeaderLayout(int headerRow, List<HeaderSegment> segments)
        {
            if (segments == null) throw new ArgumentNullException(nameof(segments));
            HeaderRow = headerRow;
            segments.Sort((a, b) => a.StartCol.CompareTo(b.StartCol));
            Segments = segments.AsReadOnly();
        }

        /// <summary>
        /// Excel 컬럼 인덱스를 논리 컬럼 인덱스로 매핑.
        /// - 세그먼트들을 좌→우로 펼친 순서로 0..N-1 을 매긴다.
        /// </summary>
        public bool TryMapExcelColumnToLogical(int excelCol, out int logicalIndex)
        {
            logicalIndex = -1;
            if (excelCol <= 0 || Segments.Count == 0) return false;

            int idx = 0;
            foreach (var seg in Segments)
            {
                if (excelCol >= seg.StartCol && excelCol <= seg.EndCol)
                {
                    logicalIndex = idx + (excelCol - seg.StartCol);
                    return true;
                }
                idx += seg.Width;
            }
            return false;
        }

        /// <summary>
        /// 논리 컬럼 인덱스를 Excel 컬럼 인덱스로 역매핑.
        /// </summary>
        public bool TryMapLogicalToExcel(int logicalIndex, out int excelCol)
        {
            excelCol = -1;
            if (logicalIndex < 0 || Segments.Count == 0) return false;

            int idx = 0;
            foreach (var seg in Segments)
            {
                if (logicalIndex < idx + seg.Width)
                {
                    int offset = logicalIndex - idx;
                    excelCol = seg.StartCol + offset;
                    return true;
                }
                idx += seg.Width;
            }
            return false;
        }

        /// <summary>
        /// Excel 행 인덱스를 데이터 rowOffset 으로 매핑.
        /// - 헤더 바로 아래 행이 rowOffset == 0.
        /// - 헤더 위쪽은 false 를 반환.
        /// </summary>
        public bool TryGetRowOffset(int excelRow, out int rowOffset)
        {
            rowOffset = excelRow - (HeaderRow + 1);
            if (rowOffset < 0) return false;
            return true;
        }
    }

    /// <summary>
    /// 헤더 세그먼트 하나(A3:C3 같은 범위).
    /// </summary>
    internal readonly struct HeaderSegment
    {
        public int StartCol { get; }
        public int EndCol { get; }
        public int Width => EndCol - StartCol + 1;

        public HeaderSegment(int startCol, int endCol)
        {
            StartCol = startCol;
            EndCol = endCol;
        }
    }

    /// <summary>
    /// Excel Range 로부터 HeaderLayout 을 구성하는 헬퍼.
    /// </summary>
    internal static class XqlHeaderLayoutScanner
    {
        /// <summary>
        /// 주어진 헤더 Range (ListObject.HeaderRowRange 또는 메타 헤더 마커)를
        /// HeaderLayout 으로 변환한다.
        /// - 여러 Area 가 있는 경우, 같은 Row 에 있는 1행 영역만 세그먼트로 사용.
        /// - 단일 Area 인 경우, Columns 전체를 하나의 세그먼트로 본다.
        /// </summary>
        public static bool TryFromHeaderRange(Excel.Worksheet ws, Excel.Range headerRange, out XqlHeaderLayout layout)
        {
            layout = null!;
            if (ws == null || headerRange == null) return false;

            var segments = new List<HeaderSegment>();

            try
            {
                Excel.Range? rng = headerRange;
                Excel.Areas? areas = null;
                try { areas = rng.Areas; } catch { areas = null; }

                if (areas != null && areas.Count > 1)
                {
                    int headerRow = 0;

                    foreach (Excel.Range area in areas)
                    {
                        try
                        {
                            int r = area.Row;
                            int rows = area.Rows.Count;
                            if (rows != 1)
                                continue;

                            if (headerRow == 0)
                                headerRow = r;
                            else if (headerRow != r)
                                continue;

                            int c = area.Column;
                            int width = area.Columns.Count;
                            if (width <= 0) continue;

                            segments.Add(new HeaderSegment(c, c + width - 1));
                        }
                        finally
                        {
                            XQLite.AddIn.XqlCommon.ReleaseCom(area);
                        }
                    }

                    if (segments.Count == 0)
                        return false;

                    layout = new XqlHeaderLayout(headerRow, segments);
                    return true;
                }
                else
                {
                    int headerRow;
                    int startCol;
                    int width;

                    try
                    {
                        headerRow = rng.Row;
                        startCol = rng.Column;
                        width = rng.Columns.Count;
                    }
                    catch
                    {
                        return false;
                    }

                    segments.Add(new HeaderSegment(startCol, startCol + width - 1));
                    layout = new XqlHeaderLayout(headerRow, segments);
                    return true;
                }
            }
            catch
            {
                return false;
            }
        }
    }
}
