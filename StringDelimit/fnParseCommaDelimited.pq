// ============================================================================
// fnParseCommaDelimited  –  Power Query (M) function
// ----------------------------------------------------------------------------
// Splits a string on commas, but any text inside brackets is treated as a
// SINGLE part even if it contains commas.
//
//   * Supported bracket pairs: ( )   [ ]   { }
//   * Nested brackets are handled correctly: "a,(b,(c,d),e),f"
//   * Unbalanced closing brackets at depth 0 are treated as normal characters
//
// NO HIERARCHIAL PARSING INSIDE THE PART
//
// Signature:
//   fnParseCommaDelimited(text as nullable text,
//                         optional keepBrackets as logical) as list
//
//   keepBrackets = true  (default) -> the returned parts KEEP their brackets:
//       "apple,(banana,cherry),[durian, fig]"
//         -> {"apple", "(banana,cherry)", "[durian, fig]"}
//   keepBrackets = false -> brackets are stripped from protected parts:
//         -> {"apple", "banana,cherry", "durian, fig"}
//
// How it works:
//   A single List.Accumulate walks the string character by character keeping
//   only three pieces of state: the current token buffer, the bracket nesting
//   depth and the list of finished parts. A comma splits a part ONLY when the
//   depth is 0. This is iterative (no recursion), so it is safe for long
//   strings and avoids M's recursive-value restrictions.
// ============================================================================

// ----- BEGIN FUNCTION CODE (copy everything below into a Blank Query) ------
(text as nullable text, optional keepBrackets as logical) as list =>
let
    keep = if keepBrackets = null then true else keepBrackets,
    str  = Text.Trim(text ?? ""),
    OpenSet  = {"(", "[", "{"},
    CloseSet = {")", "]", "}"},

    State = List.Accumulate(
        Text.ToList(str),
        [ Cur = "", Depth = 0, Parts = {} ],
        (s, c) =>
            if s[Depth] > 0 then
                // inside brackets: keep everything in the current part
                if List.Contains(CloseSet, c) then [ Cur = s[Cur] & c, Depth = s[Depth] - 1, Parts = s[Parts] ]
                else if List.Contains(OpenSet,  c) then [ Cur = s[Cur] & c, Depth = s[Depth] + 1, Parts = s[Parts] ]
                else [ Cur = s[Cur] & c, Depth = s[Depth], Parts = s[Parts] ]
            else if c = "," then
                // top-level comma -> end of current part (trim surrounding spaces)
                [ Cur = "", Depth = 0, Parts = List.Combine({ s[Parts], { Text.Trim(s[Cur]) } }) ]
            else if List.Contains(OpenSet, c) then
                [ Cur = s[Cur] & c, Depth = 1, Parts = s[Parts] ]
            else
                [ Cur = s[Cur] & c, Depth = 0, Parts = s[Parts] ]
    ),

    // flush the last token (trimmed, like all other parts)
    rawParts = List.Combine({ State[Parts], { Text.Trim(State[Cur]) } }),

    // optional: strip surrounding brackets from protected parts
    StripBrackets = (p as text) as text =>
        let
            t     = Text.Trim(p),
            l     = Text.Length(t),
            first = if l > 0 then Text.Start(t, 1) else "",
            last  = if l > 0 then Text.End(t, 1) else "",
            paired = (first = "(" and last = ")")
                  or (first = "[" and last = "]")
                  or (first = "{" and last = "}"),
            out   = if paired then Text.Range(t, 1, l - 2) else p
        in
            out,

    result = if keep then rawParts else List.Transform(rawParts, each StripBrackets(_))
in
    result
// ----- END FUNCTION CODE ----------------------------------------------------
