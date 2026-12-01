// ============================================================================
// fnDays360  –  Power Query (M) function
// ----------------------------------------------------------------------------
// Returns the number of days between two dates based on a 360-day year
// (twelve 30-day months) – the equivalent of Excel's DAYS360 function.
//
// Signature:
//   fnDays360(start as date, enddate as date, optional method as any) as number
//
//   start    : the starting date.
//   enddate  : the ending date. If enddate is earlier than start, the result
//              is negative.
//   method   : how month-ends are adjusted. Case-insensitive; accepts:
//                "US" / "USA" / "NASD" / "30U" / false  -> US method (default)
//                "European" / "EUR" / "INTL" / "ISDA" / "30E" / true -> European method
//              When omitted the US method is used (same default as Excel).
//              Any other value raises an error.
//
// US method (a.k.a. NASD / 30U/360, Excel DAYS360 with method = FALSE):
//   * If the starting date is the last day of a month, it becomes the 30th
//     day of the same month.
//   * If the ending date is the last day of a month AND the starting date is
//     earlier than the 30th day of its month, the ending date becomes the
//     1st day of the next month; otherwise the ending date becomes the 30th
//     day of the same month.
//   (February 28 in a non-leap year and February 29 in a leap year count as
//   "last day of a month".)
//
// European method (a.k.a. 30E/360, Excel DAYS360 with method = TRUE):
//   * Starting dates and ending dates that occur on the 31st day of a month
//     become the 30th day of the same month. No other adjustments.
//
// How it works:
//   Both dates are normalised according to the selected convention and then
//   the classic 30/360 formula is applied:
//       (Y2 - Y1) * 360 + (M2 - M1) * 30 + (D2 - D1)
//   where (Y2, M2) may be rolled forward one month when the US rule turns the
//   ending date into the 1st of the following month.
// ============================================================================

// ----- BEGIN FUNCTION CODE (copy everything below into a Blank Query) ------
(start as date, enddate as date, optional method as any) as number =>
let
    // ---- helper: is d the last day of its month? ---------------------------
    IsLastDay = (d as date) as logical => Date.Day(d) = Date.DaysInMonth(d),

    // ---- resolve the method argument ---------------------------------------
    m          = Text.Lower(Text.Trim(Text.From(method ?? "US"))),
    isEuropean = List.Contains({ "european", "eur", "intl", "isda", "30e", "30e/360", "true", "1" }, m),
    isUS       = List.Contains({ "us", "usa", "nasd", "30u", "30us", "false", "0" }, m),
    _error     = if isEuropean or isUS then null
                 else error "fnDays360: unknown method '" & Text.From(method) & "'. Use ""US"" or ""European"".",

    // ---- adjust the START date ----------------------------------------------
    // US: last day of month -> 30.        EU: day 31 -> 30.
    d1 = if isEuropean then
             (if Date.Day(start) = 31 then 30 else Date.Day(start))
         else
             (if IsLastDay(start) then 30 else Date.Day(start)),
    m1 = Date.Month(start),
    y1 = Date.Year(start),

    // ---- adjust the END date ------------------------------------------------
    // US: last day of month -> 1st of NEXT month when the (original) start day
    //     is earlier than the 30th, else 30th of the same month.
    // EU: day 31 -> 30.
    usEndRolls = (not isEuropean) and IsLastDay(enddate) and Date.Day(start) < 30,
    endNext    = Date.AddMonths(Date.StartOfMonth(enddate), 1),   // only used when rolling
    d2 = if isEuropean then
             (if Date.Day(enddate) = 31 then 30 else Date.Day(enddate))
         else if IsLastDay(enddate) then
             (if Date.Day(start) < 30 then 1 else 30)
         else
             Date.Day(enddate),
    m2 = if usEndRolls then Date.Month(endNext) else Date.Month(enddate),
    y2 = if usEndRolls then Date.Year(endNext)  else Date.Year(enddate),

    // ---- 30/360 day count ----------------------------------------------------
    result = (y2 - y1) * 360 + (m2 - m1) * 30 + (d2 - d1)
in
    result
// ----- END FUNCTION CODE ----------------------------------------------------
