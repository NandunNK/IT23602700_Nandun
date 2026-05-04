import openpyxl

file_path = "c:/Users/nandu/Desktop/IT23602700/test_automation/Assignment 1 - Test cases.xlsx"

try:
    wb = openpyxl.load_workbook(file_path)
    ws = wb.active
except FileNotFoundError:
    print(f"File not found: {file_path}")
    exit(1)

test_cases = [
    # 1. Question forms
    ("Neg_0001", "S", "ai ban mehema karanne?", "ඇයි බන් මෙහෙම කරන්නේ?", "Question forms", "Rationale: The overall message is a question"),
    ("Neg_0002", "M", "kavadda oyala apahu lankavata enne kiyala kiyanna puluwanda?", "කවද්ද ඔයාලා ආපහු ලංකාවට එන්නේ කියලා කියන්න පුළුවන්ද?", "Question forms", "Rationale: The overall message is a question"),
    
    # 2. Command forms
    ("Neg_0003", "S", "ikmanata methanin yanna!", "ඉක්මනට මෙතනින් යන්න!", "Command forms", "Rationale: Expresses a command"),
    ("Neg_0004", "M", "kavuruth katha karanna epa, nishshabdawa inna kiyala mama kiwwa.", "කවුරුත් කතා කරන්න එපා, නිශ්ශබ්දව ඉන්න කියලා මම කිව්වා.", "Command forms", "Rationale: Contains commands 'katha karanna epa' and 'nishshabdawa inna'"),

    # 3. Greetings
    ("Neg_0005", "S", "subha rathriyak wewa!", "සුභ රාත්‍රියක් වේවා!", "Greetings", "Rationale: A standard greeting"),
    ("Neg_0006", "M", "oyalage pawule hemotama subhama subha aluth awuruddak wewa!", "ඔයාලගේ පවුලේ හැමෝටම සුභම සුභ අලුත් අවුරුද්දක් වේවා!", "Greetings", "Rationale: New year greeting"),

    # 4. Requests
    ("Neg_0007", "S", "ane mata udawwak karanna.", "අනේ මට උදව්වක් කරන්න.", "Requests", "Rationale: Polite request using 'ane'"),
    ("Neg_0008", "M", "karunakara mage wahanaya poddak issarahata ganna puluwanda?", "කරුණාකර මගේ වාහනය පොඩ්ඩක් ඉස්සරහට ගන්න පුළුවන්ද?", "Requests", "Rationale: Request starting with 'karunakara'"),

    # 5. Responses
    ("Neg_0009", "S", "ow, mama eka dannawa.", "ඔව්, මම ඒක දන්නවා.", "Responses", "Rationale: A response starting with 'ow'"),
    ("Neg_0010", "M", "na, mama hithanne naha eka aththa kathawak kiyala.", "නෑ, මම හිතන්නේ නැහැ ඒක ඇත්ත කතාවක් කියලා.", "Responses", "Rationale: A response starting with 'na'"),

    # 6. Repeated Words
    ("Neg_0011", "S", "hemin hemin palayan.", "හෙමින් හෙමින් පලයන්.", "Repeated Words", "Rationale: Word 'hemin' is repeated"),
    ("Neg_0012", "M", "kavuruth me gane katha kale naha, eka nisa godak godak dukai.", "කවුරුත් මේ ගැන කතා කළේ නැහැ, ඒක නිසා ගොඩක් ගොඩක් දුකයි.", "Repeated Words", "Rationale: Word 'godak' is repeated"),

    # 7. Inputs with Punctuation Marks
    ("Neg_0013", "S", "hari, mama yannam... bye!", "හරි, මම යන්නම්... bye!", "Inputs with Punctuation Marks", "Rationale: Includes commas, ellipses, and exclamation mark"),
    ("Neg_0014", "M", "kohomada?! oya kiyana de mata therenne naha... monawada mehema kiwwe?", "කොහොමද?! ඔයා කියන දේ මට තේරෙන්නේ නැහැ... මොනවද මෙහෙම කිව්වේ?", "Inputs with Punctuation Marks", "Rationale: Includes ?!, ellipses, and question marks"),

    # 8. Romanization / Spelling Variants
    ("Neg_0015", "S", "man gawa salli naa.", "මං ගාව සල්ලි නෑ.", "Romanization / Spelling Variants", "Rationale: 'man' for 'මං' and 'naa' for 'නෑ'"),
    ("Neg_0016", "M", "mn eya gena mokuth danne naha, ekai mma awe.", "මං එයා ගැන මොකුත් දන්නේ නැහැ, ඒකයි මම ආවේ.", "Romanization / Spelling Variants", "Rationale: 'mn' for 'මං' and 'mma' for 'මම'"),

    # 9. Isolated English Word Insertions in Singlish
    ("Neg_0017", "S", "mata ticket ekak ganna one.", "මට ticket එකක් ගන්න ඕනේ.", "Isolated English Word Insertions in Singlish", "Rationale: English word 'ticket' inserted"),
    ("Neg_0018", "M", "ada ape gedara party ekak thiyenawa, oyalath enna one aniwaryayen.", "අද අපේ ගෙදර party එකක් තියෙනවා, ඔයාලත් එන්න ඕනේ අනිවාර්යයෙන්.", "Isolated English Word Insertions in Singlish", "Rationale: English word 'party' inserted"),

    # 10. Multi-Word English Phrases in Singlish
    ("Neg_0019", "S", "mama in a hurry.", "මම in a hurry.", "Multi-Word English Phrases in Singlish", "Rationale: English phrase 'in a hurry' inserted"),
    ("Neg_0020", "M", "eya godak upset wela hitiye, he is very disappointed in us.", "එයා ගොඩක් upset වෙලා හිටියේ, he is very disappointed in us.", "Multi-Word English Phrases in Singlish", "Rationale: English phrase 'he is very disappointed in us' inserted"),

    # 11. English Digital Terms in Singlish
    ("Neg_0021", "S", "mage account eka block wela.", "මගේ account එක block වෙලා.", "English Digital Terms in Singlish", "Rationale: Digital terms 'account' and 'block' used"),
    ("Neg_0022", "M", "internet connection eka godak slow, download karanna wela yanawa.", "internet connection එක ගොඩක් slow, download කරන්න වෙලා යනවා.", "English Digital Terms in Singlish", "Rationale: Digital terms 'internet connection' and 'download' used"),

    # 12. Platform/App Names in Singlish
    ("Neg_0023", "S", "mama Facebook eke dekka.", "මම Facebook එකේ දැක්කා.", "Platform/App Names in Singlish", "Rationale: Platform name 'Facebook' used"),
    ("Neg_0024", "M", "oya mata Instagram eken message ekak danna, eka lesi wei.", "ඔයා මට Instagram එකෙන් message එකක් දාන්න, ඒක ලේසි වෙයි.", "Platform/App Names in Singlish", "Rationale: Platform name 'Instagram' used"),

    # 13. English Abbreviations/Acronyms in Singlish
    ("Neg_0025", "S", "mata PDF eka ewanna.", "මට PDF එක එවන්න.", "English Abbreviations/Acronyms in Singlish", "Rationale: Acronym 'PDF' used"),
    ("Neg_0026", "M", "ape CEO ada meeting ekata enne naha, VIP kenek enawa lu.", "අපේ CEO අද meeting එකට එන්නේ නැහැ, VIP කෙනෙක් එනවා ලු.", "English Abbreviations/Acronyms in Singlish", "Rationale: Acronyms 'CEO' and 'VIP' used"),

    # 14. English Clipped Forms in Singlish
    ("Neg_0027", "S", "mata bio class ekak thiyenawa.", "මට bio class එකක් තියෙනවා.", "English Clipped Forms in Singlish", "Rationale: Clipped form 'bio' used"),
    ("Neg_0028", "M", "ada lab eka wada naha, maths lec eka vitharai thiyenne.", "අද lab එක වැඩ නැහැ, maths lec එක විතරයි තියෙන්නේ.", "English Clipped Forms in Singlish", "Rationale: Clipped forms 'lab' and 'lec' used"),

    # 15. Place Names Embedded in Singlish
    ("Neg_0029", "S", "mama Kandy gihin ennam.", "මම Kandy ගිහින් එන්නම්.", "Place Names Embedded in Singlish", "Rationale: Place name 'Kandy' used"),
    ("Neg_0030", "M", "ape nenda Colombo wala idan Nuwara Eliya walata yanawa lu.", "අපේ නැන්දා Colombo වල ඉඳන් Nuwara Eliya වලට යනවා ලු.", "Place Names Embedded in Singlish", "Rationale: Place names 'Colombo' and 'Nuwara Eliya' used"),

    # 16. Person Names Embedded in Singlish
    ("Neg_0031", "S", "Nimal mata kiwwa yanna kiyala.", "Nimal මට කිව්වා යන්න කියලා.", "Person Names Embedded in Singlish", "Rationale: Person name 'Nimal' used"),
    ("Neg_0032", "M", "Kamal saha Sunethra kiyanne lankawe inna daksama aya lu.", "Kamal සහ Sunethra කියන්නේ ලංකාවේ ඉන්න දක්ෂම අය ලු.", "Person Names Embedded in Singlish", "Rationale: Person names 'Kamal' and 'Sunethra' used"),

    # 17. Inputs with Numbers and Numeric Suffixes
    ("Neg_0033", "S", "oya 2weni dawase enawada?", "ඔයා 2වෙනි දවසේ එනවද?", "Inputs with Numbers and Numeric Suffixes", "Rationale: Number with suffix '2weni'"),
    ("Neg_0034", "M", "lamai 5denek ekathu wela mage 3weni prashnayata uththara dunna.", "ළමයි 5දෙනෙක් එකතු වෙලා මගේ 3වෙනි ප්‍රශ්නයට උත්තර දුන්නා.", "Inputs with Numbers and Numeric Suffixes", "Rationale: Numbers with suffixes '5denek' and '3weni'"),

    # 18. Inputs with Currency
    ("Neg_0035", "S", "eka 500LKR wei.", "ඒක 500LKR වෙයි.", "Inputs with Currency", "Rationale: Currency '500LKR' used"),
    ("Neg_0036", "M", "mata USD 50k evanna puluwanda? eka loku udawwak.", "මට USD 50ක් එවන්න පුළුවන්ද? ඒක ලොකු උදව්වක්.", "Inputs with Currency", "Rationale: Currency 'USD 50k' used"),

    # 19. Inputs with Time Formats
    ("Neg_0037", "S", "heta udesana 8.30am wela.", "හෙට උදේසන 8.30am වෙලා.", "Inputs with Time Formats", "Rationale: Time format '8.30am' used"),
    ("Neg_0038", "M", "ape paantiya 10:45AM walata patan gannawa kiyala eya kiwwa.", "අපේ පන්තිය 10:45AM වලට පටන් ගන්නවා කියලා එයා කිව්වා.", "Inputs with Time Formats", "Rationale: Time format '10:45AM' used"),

    # 20. Inputs with Dates
    ("Neg_0039", "S", "eka 2024-05-12 dawase.", "ඒක 2024-05-12 දවසේ.", "Inputs with Dates", "Rationale: Date format '2024-05-12' used"),
    ("Neg_0040", "M", "mage upan dinaya thiyenne 1990 December 25 weni data.", "මගේ උපන් දිනය තියෙන්නේ 1990 December 25 වෙනි දාට.", "Inputs with Dates", "Rationale: Date format '1990 December 25' used"),

    # 21. Inputs with Unit of Measurements
    ("Neg_0041", "S", "bara 5kg kiyala thibuna.", "බර 5kg කියලා තිබුණා.", "Inputs with Unit of Measurements", "Rationale: Unit of measurement '5kg' used"),
    ("Neg_0042", "M", "mama ude pandara 2km withara duwala thama gedara enne.", "මම උදේ පාන්දර 2km විතර දුවලා තමා ගෙදර එන්නේ.", "Inputs with Unit of Measurements", "Rationale: Unit of measurement '2km' used"),

    # 22. Inputs with Slang and Casual Phrasing
    ("Neg_0043", "S", "pattama athal eka bro!", "පට්ටම ආතල් එක bro!", "Inputs with Slang and Casual Phrasing", "Rationale: Slang 'pattama athal' used"),
    ("Neg_0044", "M", "sirawatama uba kiyapu deyak thama! eka maru kattak!", "සිරාවටම උඹ කියපු දෙයක් තමා! ඒක මාර කට්ටක්!", "Inputs with Slang and Casual Phrasing", "Rationale: Slang 'sirawatama' and 'maru kattak' used"),

    # 23. Online Indentifiers in Singlish
    ("Neg_0045", "S", "mage email eka nimal@xyz.com", "මගේ email එක nimal@xyz.com", "Online Indentifiers in Singlish", "Rationale: Email identifier 'nimal@xyz.com' used"),
    ("Neg_0046", "M", "oya website eka www.google.com eken balanna puluwan neda?", "ඔයා website එක www.google.com එකෙන් බලන්න පුළුවන් නේද?", "Online Indentifiers in Singlish", "Rationale: Website identifier 'www.google.com' used"),

    # 24. Inputs Containing Emojis
    ("Neg_0047", "S", "oyata kohomada? 😁", "ඔයාට කොහොමද? 😁", "Inputs Containing Emojis", "Rationale: Includes an emoji"),
    ("Neg_0048", "M", "mama ada wadata enne naha, asanipayen inne 🤒 😢", "මම අද වැඩට එන්නේ නැහැ, අසනීපයෙන් ඉන්නේ 🤒 😢", "Inputs Containing Emojis", "Rationale: Includes multiple emojis"),

    # Extra 2 (Any type)
    ("Neg_0049", "S", "oyage nama mokakda anee?", "ඔයාගේ නම මොකක්ද අනේ?", "Question forms", "Rationale: Overall message is a question"),
    ("Neg_0050", "S", "yaman gihin balapan!", "යමන් ගිහින් බලපන්!", "Command forms", "Rationale: Expresses a command with 'yaman'")
]

# Write headers for new columns G and H
ws.cell(row=1, column=7).value = "Singlish input types covered"
ws.cell(row=1, column=8).value = "Evidence or rationale for the input type covered"

start_row = 2
for tc in test_cases:
    ws.cell(row=start_row, column=1).value = tc[0] # TC ID
    ws.cell(row=start_row, column=2).value = tc[1] # Input length type
    ws.cell(row=start_row, column=3).value = tc[2] # Input
    ws.cell(row=start_row, column=4).value = tc[3] # Expected output
    # Clear Actual output and Status
    ws.cell(row=start_row, column=5).value = ""
    ws.cell(row=start_row, column=6).value = ""
    # Fill our custom rationale columns
    ws.cell(row=start_row, column=7).value = tc[4]
    ws.cell(row=start_row, column=8).value = tc[5]
    start_row += 1

wb.save(file_path)
print("Populated Excel file.")
