import std/unittest
import nimahk/hotstrings

suite "application-fed hotstrings":
  test "longest suffix wins and declaration order breaks ties":
    let matcher = newHotstringMatcher([
      HotstringRule(trigger: "b", replacement: "short"),
      HotstringRule(trigger: "AB", replacement: "first", caseMode: hotstringIgnoreCase),
      HotstringRule(trigger: "ab", replacement: "second")
    ])
    let expansion = matcher.feedText("prefixab").get()
    check expansion.trigger == "AB"
    check expansion.replacement == "first"
    check expansion.eraseRunes == 2

  test "boundary matches preserve the delimiter and reset history":
    let matcher = newHotstringMatcher([
      HotstringRule(trigger: "雪", replacement: "snow", ending: hotstringOnBoundary)
    ])
    check matcher.feedText("雪").isNone
    check matcher.feedBoundary().get().eraseRunes == 1
    check matcher.feedBoundary().isNone

  test "unicode scalar counts and literal case":
    let matcher = newHotstringMatcher([
      HotstringRule(trigger: "Ä🦊", replacement: "fox", caseMode: hotstringIgnoreCase),
      HotstringRule(trigger: "É", replacement: "capital only")
    ])
    check matcher.feedText("ä🦊").get().eraseRunes == 2
    check matcher.feedText("é").isNone
    check matcher.feedText("É").get().replacement == "capital only"

  test "suffix fallbacks survive a longer nonterminal prefix":
    let matcher = newHotstringMatcher([
      HotstringRule(trigger: "abcd", replacement: "long"),
      HotstringRule(trigger: "bc", replacement: "suffix")
    ])
    check matcher.feedText("abc").get().replacement == "suffix"
    check matcher.feedText("d").get().replacement == "long"

  test "backspace recovers recent states and reset forgets earlier input":
    let matcher = newHotstringMatcher([
      HotstringRule(trigger: "abcd", replacement: "match")
    ])
    check matcher.feedText("abc🦊").isNone
    matcher.feedBackspace()
    check matcher.feedText("d").isSome
    matcher.reset()
    matcher.feedBackspace()
    check matcher.feedText("d").isNone

  test "commit chunks only propose at the final cursor":
    let matcher = newHotstringMatcher([
      HotstringRule(trigger: "ab", replacement: "match")
    ])
    check matcher.feedText("abx").isNone
    check matcher.feedText("").isNone
    check matcher.feedText("ab").isSome

  test "invalid UTF-8 rejects the whole chunk and configuration":
    let matcher = newHotstringMatcher([
      HotstringRule(trigger: "abc", replacement: "match")
    ])
    discard matcher.feedText("ab")
    for invalid in ["x\xFF", "\xED\xA0\x80", "\xE0\x80\x80", "\xF4\x90\x80\x80"]:
      expect ValueError:
        discard matcher.feedText(invalid)
    check matcher.feedText("c").isSome
    expect ValueError:
      discard newHotstringMatcher([HotstringRule(trigger: "", replacement: "empty")])
    expect ValueError:
      discard newHotstringMatcher([HotstringRule(trigger: "a", replacement: "\xFF")])

  test "matcher with no rules accepts input and keeps no matching state":
    let matcher = newHotstringMatcher([])
    check matcher.feedText("text").isNone
    matcher.feedBackspace()
    check matcher.feedBoundary().isNone
