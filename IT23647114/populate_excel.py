import openpyxl
from openpyxl.styles import Alignment

# Create a NEW workbook instead of loading
wb = openpyxl.Workbook()
ws = wb.active
ws.title = " Test cases" # The script expects this sheet name

# Renaming 'Input' to 'Singlish Input' and 'Singlish input types covered' to 'Input Type'
# to avoid confusion in the automation script's column detection.
headers = ['TC ID', 'Input length type', 'Singlish Input', 'Expected output', 'Actual output', 'Status', 'Input Type', 'Evidence or rationale for the input type covered']
for i, h in enumerate(headers, 1):
    ws.cell(row=1, column=i).value = h

data = [
    # 1. Question forms
    ["Neg_0001", "S", "Kohomada sapa saneepa?", "කොහොමද සැප සනීප?", "", "", "Question forms", "Rationale: The input is a question about well-being."],
    ["Neg_0002", "S", "Mokatada mehema kale?", "මොකටද මෙහෙම කළේ?", "", "", "Question forms", "Rationale: Asks a 'why' question in chat style."],
    
    # 2. Command forms
    ["Neg_0003", "S", "Meka ikmanata karanna.", "මේක ඉක්මනට කරන්න.", "", "", "Command forms", "Rationale: A direct command to finish something."],
    ["Neg_0004", "S", "Eheta yanna epa.", "එහෙට යන්න එපා.", "", "", "Command forms", "Rationale: A negative command telling someone not to go."],
    
    # 3. Greetings
    ["Neg_0005", "S", "Suba dawasak wewa!", "සුබ දවසක් වේවා!", "", "", "Greetings", "Rationale: A standard morning/day greeting."],
    ["Neg_0006", "S", "Ayubowan machan.", "ආයුබෝවන් මචන්.", "", "", "Greetings", "Rationale: Combining formal greeting with informal 'machan'."],
    
    # 4. Requests
    ["Neg_0007", "S", "Mata udawwak karanna.", "මට උදව්වක් කරන්න.", "", "", "Requests", "Rationale: Asking for help."],
    ["Neg_0008", "S", "Karunakarala meka denna.", "කරුණාකරලා මේක දෙන්න.", "", "", "Requests", "Rationale: A polite request using 'Karunakarala'."],
    
    # 5. Responses
    ["Neg_0009", "S", "Ow mama ennam.", "ඔව් මම එන්නම්.", "", "", "Responses", "Rationale: Responding with 'Yes' and a future action."],
    ["Neg_0010", "S", "Ne mata be.", "නෑ මට බෑ.", "", "", "Responses", "Rationale: A negative response."],
    
    # 6. Repeated Words
    ["Neg_0011", "S", "Hari hari mama dannawa.", "හරි හරි මම දන්නවා.", "", "", "Repeated Words", "Rationale: Uses 'Hari' twice for emphasis."],
    ["Neg_0012", "S", "Nikan nikan katha karanna.", "නිකන් නිකන් කතා කරන්න.", "", "", "Repeated Words", "Rationale: Uses 'Nikan' twice in a sentence."],
    
    # 7. Inputs with Punctuation Marks
    ["Neg_0013", "S", "Mokakda me???", "මොකක්ද මේ???", "", "", "Inputs with Punctuation Marks", "Rationale: Uses triple question marks."],
    ["Neg_0014", "S", "Aiyo! ai me?", "අයියෝ! ඇයි මේ?", "", "", "Inputs with Punctuation Marks", "Rationale: Uses exclamation and question marks."],
    
    # 8. Romanization / Spelling Variants
    ["Neg_0015", "S", "Api yanwa.", "අපි යනවා.", "", "", "Romanization / Spelling Variants", "Rationale: Uses 'yanwa' instead of 'yanawa'."],
    ["Neg_0016", "S", "Api den ymu.", "අපි දැන් යමු.", "", "", "Romanization / Spelling Variants", "Rationale: Uses 'ymu' for 'yamu' and 'den' for 'dan'."],
    
    # 9. Isolated English Word Insertions in Singlish
    ["Neg_0017", "S", "Mage computer eka hari ne.", "මගේ computer එක හරි නෑ.", "", "", "Isolated English Word Insertions in Singlish", "Rationale: Inserted the English word 'computer'."],
    ["Neg_0018", "S", "Mama ada school giye ne.", "මම අද school ගියේ නෑ.", "", "", "Isolated English Word Insertions in Singlish", "Rationale: Inserted the English word 'school'."],
    
    # 10. Multi-Word English Phrases in Singlish
    ["Neg_0019", "S", "I am busy ada.", "I am busy අද.", "", "", "Multi-Word English Phrases in Singlish", "Rationale: Inserted 'I am busy' phrase."],
    ["Neg_0020", "S", "Happy birthday to you.", "Happy birthday to you.", "", "", "Multi-Word English Phrases in Singlish", "Rationale: Inserted the English greeting phrase."],
    
    # 11. English Digital Terms in Singlish
    ["Neg_0021", "S", "Data iwarai machan.", "Data ඉවරයි මචන්.", "", "", "English Digital Terms in Singlish", "Rationale: Uses the digital term 'Data'."],
    ["Neg_0022", "S", "Email ekak ewanna.", "Email එකක් එවන්න.", "", "", "English Digital Terms in Singlish", "Rationale: Uses the digital term 'Email'."],
    
    # 12. Platform/App Names in Singlish
    ["Neg_0023", "S", "Facebook eke hitiye.", "Facebook එකේ හිටියේ.", "", "", "Platform/App Names in Singlish", "Rationale: Mentioned 'Facebook'."],
    ["Neg_0024", "S", "Zoom eken enna.", "Zoom එකෙන් එන්න.", "", "", "Platform/App Names in Singlish", "Rationale: Mentioned 'Zoom'."],
    
    # 13. English Abbreviations/Acronyms in Singlish
    ["Neg_0025", "S", "ASAP ewanna.", "ASAP එවන්න.", "", "", "English Abbreviations/Acronyms in Singlish", "Rationale: Uses 'ASAP' acronym."],
    ["Neg_0026", "S", "NIC eka danna.", "NIC එක දාන්න.", "", "", "English Abbreviations/Acronyms in Singlish", "Rationale: Uses 'NIC' acronym."],
    
    # 14. English Clipped Forms in Singlish
    ["Neg_0027", "S", "Mage phn eka nathi una.", "මගේ phone එක නැති වුණා.", "", "", "English Clipped Forms in Singlish", "Rationale: Uses 'phn' as a clipped form of phone."],
    ["Neg_0028", "S", "Lab eka thiyenawa.", "Lab එක තියෙනවා.", "", "", "English Clipped Forms in Singlish", "Rationale: Uses 'Lab' as a clipped form."],
    
    # 15. Place Names Embedded in Singlish
    ["Neg_0029", "S", "Kandy yanawa heta.", "Kandy යනවා හෙට.", "", "", "Place Names Embedded in Singlish", "Rationale: Mentioned 'Kandy'."],
    ["Neg_0030", "S", "Colombo wala inne.", "Colombo වල ඉන්නේ.", "", "", "Place Names Embedded in Singlish", "Rationale: Mentioned 'Colombo'."],
    
    # 16. Person Names Embedded in Singlish
    ["Neg_0031", "S", "Amal thamai kiwwe.", "Amal තමයි කිව්වේ.", "", "", "Person Names Embedded in Singlish", "Rationale: Mentioned the name 'Amal'."],
    ["Neg_0032", "S", "Sunil enawa kiwwa.", "Sunil එනවා කිව්වා.", "", "", "Person Names Embedded in Singlish", "Rationale: Mentioned the name 'Sunil'."],
    
    # 17. Inputs with Numbers and Numeric Suffixes
    ["Neg_0033", "S", "5 denek awa.", "5 දෙනෙක් ආවා.", "", "", "Inputs with Numbers and Numeric Suffixes", "Rationale: Uses number '5' with suffix 'denek'."],
    ["Neg_0034", "S", "100 denak hitiya.", "100 දෙනෙක් හිටියා.", "", "", "Inputs with Numbers and Numeric Suffixes", "Rationale: Uses number '100'."],
    
    # 18. Inputs with Currency
    ["Neg_0035", "S", "Rs. 500 k denna.", "Rs. 500 ක් දෙන්න.", "", "", "Inputs with Currency", "Rationale: Uses 'Rs. 500'."],
    ["Neg_0036", "S", "USD 100 k kochcharada?", "USD 100 ක් කොච්චරද?", "", "", "Inputs with Currency", "Rationale: Uses 'USD 100'."],
    
    # 19. Inputs with Time Formats
    ["Neg_0037", "S", "10:30 ta enna.", "10:30 ට එන්න.", "", "", "Inputs with Time Formats", "Rationale: Uses time '10:30'."],
    ["Neg_0038", "S", "Hawasa 5 ta.", "හවස 5 ට.", "", "", "Inputs with Time Formats", "Rationale: Uses time '5'."],
    
    # 20. Inputs with Dates
    ["Neg_0039", "S", "2024-05-10 dawasa.", "2024-05-10 දවස.", "", "", "Inputs with Dates", "Rationale: Uses date format '2024-05-10'."],
    ["Neg_0040", "S", "May 20 wenakan.", "May 20 වෙනකන්.", "", "", "Inputs with Dates", "Rationale: Uses date 'May 20'."],
    
    # 21. Inputs with Unit of Measurements
    ["Neg_0041", "S", "5kg k ganna.", "5kg ක් ගන්න.", "", "", "Inputs with Unit of Measurements", "Rationale: Uses unit '5kg'."],
    ["Neg_0042", "S", "10km k dura.", "10km ක් දුර.", "", "", "Inputs with Unit of Measurements", "Rationale: Uses unit '10km'."],
    
    # 22. Inputs with Slang and Casual Phrasing
    ["Neg_0043", "S", "Uba mara porakne.", "උඹ මාර පොරක්නේ.", "", "", "Inputs with Slang and Casual Phrasing", "Rationale: Uses slang 'Uba' and 'porakne'."],
    ["Neg_0044", "S", "Aiyo salli machan.", "අයියෝ සල්ලි මචන්.", "", "", "Inputs with Slang and Casual Phrasing", "Rationale: Uses casual phrase 'Aiyo salli'."],
    
    # 23. Online Identifiers in Singlish
    ["Neg_0045", "S", "www.google.lk balanna.", "www.google.lk බලන්න.", "", "", "Online Identifiers in Singlish", "Rationale: Includes a URL."],
    ["Neg_0046", "S", "test@gmail.com ekata ewanna.", "test@gmail.com එකට එවන්න.", "", "", "Online Identifiers in Singlish", "Rationale: Includes an email address."],
    
    # 24. Inputs Containing Emojis
    ["Neg_0047", "S", "Mara wedakne :)", "මාර වැඩක්නේ :)", "", "", "Inputs Containing Emojis", "Rationale: Includes a smiley face symbol."],
    ["Neg_0048", "S", "Happy Birthday! (cake)", "Happy Birthday! (cake)", "", "", "Inputs Containing Emojis", "Rationale: Includes a text representation of a cake emoji."],
    
    # Extra (Mixed/Complex)
    ["Neg_0049", "M", "Meka mara complex case ekakne.", "මේක මාර complex case එකක්නේ.", "", "", "Isolated English Word Insertions in Singlish", "Rationale: Multi-word English insertion in casual text."],
    ["Neg_0050", "M", "Oyata puluwannam heta 10am ta Zoom link eka ewanna.", "ඔයාට පුළුවන්නම් හෙට 10am ට Zoom link එක එවන්න.", "", "", "Platform/App Names in Singlish", "Rationale: Mixed digital terms, times and platform names."]
]

# Write data
for r_idx, row_data in enumerate(data, 2):
    for c_idx, value in enumerate(row_data, 1):
        ws.cell(row=r_idx, column=c_idx).value = value

wb.save('c:/test_automation/test_automation/Assignment 1 - Test cases.xlsx')
print("Created a NEW Excel file with improved column names.")
