"""Convert a USD amount to the words used on the CI's
'SAY TOTAL US DOLLARS ...' line, e.g.
    591.53 -> "FIVE HUNDRED NINETY-ONE DOLLARS AND FIFTY-THREE CENTS ONLY"
"""

_ONES = ["", "ONE", "TWO", "THREE", "FOUR", "FIVE", "SIX", "SEVEN", "EIGHT", "NINE",
         "TEN", "ELEVEN", "TWELVE", "THIRTEEN", "FOURTEEN", "FIFTEEN", "SIXTEEN",
         "SEVENTEEN", "EIGHTEEN", "NINETEEN"]
_TENS = ["", "", "TWENTY", "THIRTY", "FORTY", "FIFTY", "SIXTY", "SEVENTY", "EIGHTY", "NINETY"]
_SCALES = [(1_000_000_000, "BILLION"), (1_000_000, "MILLION"), (1_000, "THOUSAND"), (100, "HUNDRED")]


def _three_digit_words(n: int) -> str:
    words = []
    hundreds, rem = divmod(n, 100)
    if hundreds:
        words.append(f"{_ONES[hundreds]} HUNDRED")
    if rem:
        if rem < 20:
            words.append(_ONES[rem])
        else:
            tens, ones = divmod(rem, 10)
            words.append(_TENS[tens] + (f"-{_ONES[ones]}" if ones else ""))
    return " ".join(words)


def _int_to_words(n: int) -> str:
    if n == 0:
        return "ZERO"
    parts = []
    for value, name in [(1_000_000_000, "BILLION"), (1_000_000, "MILLION"), (1_000, "THOUSAND")]:
        if n >= value:
            count, n = divmod(n, value)
            parts.append(f"{_three_digit_words(count)} {name}")
    if n:
        parts.append(_three_digit_words(n))
    return " ".join(parts)


def say_total_usd(amount: float) -> str:
    cents = round(amount * 100)
    dollars, cents = divmod(cents, 100)
    dollars_words = _int_to_words(dollars)
    dollar_unit = "DOLLAR" if dollars == 1 else "DOLLARS"
    if cents:
        cents_words = _int_to_words(cents)
        cent_unit = "CENT" if cents == 1 else "CENTS"
        return f"SAY TOTAL US DOLLARS USD {dollars_words} {dollar_unit} AND {cents_words} {cent_unit} ONLY"
    return f"SAY TOTAL US DOLLARS USD {dollars_words} {dollar_unit} ONLY"


if __name__ == "__main__":
    assert say_total_usd(591.53) == (
        "SAY TOTAL US DOLLARS USD FIVE HUNDRED NINETY-ONE DOLLARS AND FIFTY-THREE CENTS ONLY"
    )
    print("ok")
