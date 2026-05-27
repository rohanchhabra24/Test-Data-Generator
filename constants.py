# constants.py

# 24 Hardcoded Scenarios for PAN Field 1
SCENARIOS_PAN1 = [
    {"id": "S01", "label": "Valid tokenized/detokenized", "token_value": "ABCDE1234F", "detoken_value": "ZYXWV9876K"},
    {"id": "S02", "label": "Lowercase", "token_value": "abcde1234f", "detoken_value": "zyxwv9876k"},
    {"id": "S03", "label": "Leading space", "token_value": " ABCDE1234", "detoken_value": " ZYXWV9876"},
    {"id": "S04", "label": "Trailing space", "token_value": "ABCDE1234 ", "detoken_value": "ZYXWV9876 "},
    {"id": "S05", "label": "Mixed Case", "token_value": "AbCdE1234f", "detoken_value": "ZyxWv9876k"},
    {"id": "S06", "label": "All zeroes", "token_value": "0000000000", "detoken_value": "0000000000"},
    {"id": "S07", "label": "All nines", "token_value": "9999999999", "detoken_value": "9999999999"},
    {"id": "S08", "label": "Special character in middle", "token_value": "ABCD-1234F", "detoken_value": "ZYXW-9876K"},
    {"id": "S09", "label": "Numeric only", "token_value": "1234567890", "detoken_value": "0987654321"},
    {"id": "S10", "label": "Alpha only", "token_value": "ABCDEFGHIJ", "detoken_value": "ZYXWVUTSRQ"},
    {"id": "S11", "label": "Under-length (8 chars)", "token_value": "ABCDE123", "detoken_value": "ZYXWV987"},
    {"id": "S12", "label": "Over-length (12 chars)", "token_value": "ABCDE123456F", "detoken_value": "ZYXWV987654K"},
    {"id": "S13", "label": "Empty string", "token_value": "", "detoken_value": ""},
    {"id": "S14", "label": "Literal NULL", "token_value": "NULL", "detoken_value": "NULL"},
    {"id": "S15", "label": "Leading & trailing space", "token_value": " ABCDE123 ", "detoken_value": " ZYXWV987 "},
    {"id": "S16", "label": "Special character prefix", "token_value": "##CDE1234F", "detoken_value": "$$XWV9876K"},
    {"id": "S17", "label": "Special character suffix", "token_value": "BCDE1234F#", "detoken_value": "YXWV9876K$"},
    {"id": "S18", "label": "Unicode characters", "token_value": "ABCDE1234Ñ", "detoken_value": "ZYXWV9876Ç"},
    {"id": "S19", "label": "Repeating pattern", "token_value": "AAAAA1111A", "detoken_value": "ZZZZZ9999Z"},
    {"id": "S20", "label": "Swapped digits & letters", "token_value": "12345ABCDE", "detoken_value": "98765ZYXWV"},
    {"id": "S21", "label": "Letter in digits area", "token_value": "ABCDE1A34F", "detoken_value": "ZYXWV9K76K"},
    {"id": "S22", "label": "Masked with X", "token_value": "XXXXX1234X", "detoken_value": "XXXXX9876X"},
    {"id": "S23", "label": "Tab character suffix", "token_value": "ABCDE1234\t", "detoken_value": "ZYXWV9876\t"},
    {"id": "S24", "label": "Angle brackets surround", "token_value": "<CDE1234F>", "detoken_value": "<YXWV9876>"}
]

# 24 Hardcoded Scenarios for PAN Field 2
SCENARIOS_PAN2 = [
    {"id": "S01", "label": "Valid tokenized/detokenized", "token_value": "PQRST5678L", "detoken_value": "LKJHG4321M"},
    {"id": "S02", "label": "Lowercase", "token_value": "pqrst5678l", "detoken_value": "lkjhg4321m"},
    {"id": "S03", "label": "Leading space", "token_value": " PQRST5678", "detoken_value": " LKJHG4321"},
    {"id": "S04", "label": "Trailing space", "token_value": "PQRST5678 ", "detoken_value": "LKJHG4321 "},
    {"id": "S05", "label": "Mixed Case", "token_value": "PqRsT5678l", "detoken_value": "LkjHg4321m"},
    {"id": "S06", "label": "All zeroes", "token_value": "0000000000", "detoken_value": "0000000000"},
    {"id": "S07", "label": "All nines", "token_value": "9999999999", "detoken_value": "9999999999"},
    {"id": "S08", "label": "Special character in middle", "token_value": "PQRS-5678L", "detoken_value": "LKJH-4321M"},
    {"id": "S09", "label": "Numeric only", "token_value": "9876543210", "detoken_value": "0123456789"},
    {"id": "S10", "label": "Alpha only", "token_value": "PQRSTUVWXY", "detoken_value": "LKJIHGFEDC"},
    {"id": "S11", "label": "Under-length (8 chars)", "token_value": "PQRST567", "detoken_value": "LKJHG432"},
    {"id": "S12", "label": "Over-length (12 chars)", "token_value": "PQRST567890L", "detoken_value": "LKJHG432109M"},
    {"id": "S13", "label": "Empty string", "token_value": "", "detoken_value": ""},
    {"id": "S14", "label": "Literal NULL", "token_value": "NULL", "detoken_value": "NULL"},
    {"id": "S15", "label": "Leading & trailing space", "token_value": " PQRST567 ", "detoken_value": " LKJHG432 "},
    {"id": "S16", "label": "Special character prefix", "token_value": "&&RST5678L", "detoken_value": "%%JHG4321M"},
    {"id": "S17", "label": "Special character suffix", "token_value": "QRST5678L&", "detoken_value": "KJHG4321M%"},
    {"id": "S18", "label": "Unicode characters", "token_value": "PQRST5678Ø", "detoken_value": "LKJHG4321Å"},
    {"id": "S19", "label": "Repeating pattern", "token_value": "PPPPP5555P", "detoken_value": "LLLLL4444L"},
    {"id": "S20", "label": "Swapped digits & letters", "token_value": "56789PQRST", "detoken_value": "43210LKJHG"},
    {"id": "S21", "label": "Letter in digits area", "token_value": "PQRST5B78L", "detoken_value": "LKJHG4H21M"},
    {"id": "S22", "label": "Masked with X", "token_value": "XXXXX5678X", "detoken_value": "XXXXX4321X"},
    {"id": "S23", "label": "Tab character suffix", "token_value": "PQRST5678\t", "detoken_value": "LKJHG4321\t"},
    {"id": "S24", "label": "Angle brackets surround", "token_value": "<RST5678L>", "detoken_value": "<JHG4321M>"}
]

# Scenario mapping lookup table
SCENARIO_MAP = {
    "PAN1": SCENARIOS_PAN1,
    "PAN2": SCENARIOS_PAN2,
}
