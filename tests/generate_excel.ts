// generate_excel.ts
import * as XLSX from 'xlsx';
import fs from 'fs';

const testCases = [
  {
    "TC ID": "Pos_Fun_0001",
    "Test case name": "Convert technical abbreviations in a sentence",
    "Input length type": "S",
    "Input": "Monitor eka vaeda karanava.",
    "Expected output": "Monitor එක වැඩ කරනව.",
    "Actual output": "Monitor එක වැඩ කරනව.",
    "Status": "Pass",
    "Accuracy justification/ Description of issue type": "Technical abbreviation 'Monitor' is correctly preserved while 'veada karanawa' is transliterated.",
    "What is covered by the test": "· Names / places / common English words\n· Mixed Singlish + English \n· Simple sentence\n· S (≤30 characters)\n· Accuracy validation"
  },
  {
    "TC ID": "Pos_Fun_0002",
    "Test case name": "Convert currency with decimal points",
    "Input length type": "S",
    "Input": "Rs. 15000.00 k venavadha?",
    "Expected output": "Rs. 15000.00 ක් වෙනවද? ",
    "Actual output": "Rs. 15000.00 ක් වෙනවද? ",
    "Status": "Pass",
    "Accuracy justification/ Description of issue type": "Currency abbreviation 'Rs.' and decimal values are correctly preserved while only Sinhala portions are transliterated.",
    "What is covered by the test": "· Numbers / Symbols\n· Interrogative\n· S (≤30 characters)\n· Accuracy validation"
  },
  {
    "TC ID": "Pos_Fun_0003",
    "Test case name": "Compound sentence with logical conjunction",
    "Input length type": "M",
    "Input": "mama gedhara yanava, haebaeyi oyaa enavanan vitharayi",
    "Expected output": "මම ගෙදර යනව, හැබැයි ඔයා එනවනන් විතරයි",
    "Actual output": "මම ගෙදර යනව, හැබැයි ඔයා එනවනන් විතරයි",
    "Status": "Pass",
    "Accuracy justification/ Description of issue type": "Compound sentence with conjunction 'haebaeyi' ('but') is handled correctly.",
    "What is covered by the test": "· Interrogative\n· M (31-60 characters)\n· Accuracy validation"
  },
  {
    "TC ID": "Pos_Fun_0004",
    "Test case name": "Mixed English word inside complex Sinhala sentence",
    "Input length type": "M",
    "Input": "mama campus enavaa, haebaeyi oyaa enavanam vitharayi",
    "Expected output": "මම campus එනවා, හැබැයි ඔයා එනවනම් විතරයි",
    "Actual output": "මම campus එනවා, හැබැයි ඔයා එනවනම් විතරයි",
    "Status": "Pass",
    "Accuracy justification/ Description of issue type": "Mixed English word 'campus' inside complex Sinhala sentence is preserved correctly.",
    "What is covered by the test": "· Names / places / common English words\n· M (31-60 characters)\n· Accuracy validation"
  },
  {
    "TC ID": "Pos_Fun_0005",
    "Test case name": "Handling of units of measurement",
    "Input length type": "S",
    "Input": "mata parippu 500g dhenna.",
    "Expected output": "මට පරිප්පු 500g දෙන්න",
    "Actual output": "මට පරිප්පු 500g දෙන්න",
    "Status": "Pass",
    "Accuracy justification/ Description of issue type": "Units of measurement with numeric values are preserved correctly (e.g., 500g).",
    "What is covered by the test": "· Numbers / Symbols\n· S (≤30 characters)\n· Accuracy validation"
  },
  {
    "TC ID": "Pos_Fun_0006",
    "Test case name": "Proper nouns - City names",
    "Input length type": "M",
    "Input": "gaalla kiyanne lassana nagarayak.",
    "Expected output": "ගාල්ල කියන්නෙ ලස්සන නගරයක්.",
    "Actual output": "ගාල්ල කියන්නෙ ලස්සන නගරයක්.",
    "Status": "Pass",
    "Accuracy justification/ Description of issue type": "Proper noun 'Gaalla' (Galle) is correctly transliterated as a city name.",
    "What is covered by the test": "· Names / places / common English words\n· M (31-60 characters)\n· Accuracy validation"
  },
  {
    "TC ID": "Neg_Fun_0001",
    "Test case name": "Convert email address in a sentence",
    "Input length type": "M",
    "Input": "mata email ekak dhaanavadha meekata : abc@gmail.com",
    "Expected output": "මට email එකක් දානවද මේකට : abc@gmail.com",
    "Actual output": "මට email එකක් දානවද මේකට : අබc@gmail.com",
    "Status": "Fail",
    "Accuracy justification/ Description of issue type": "Email address abc@example.com is correctly preserved without modification.",
    "What is covered by the test": "· Numbers / Symbols\n· M (31-60 characters)\n· Accuracy validation"
  },
  {
    "TC ID": "Pos_Fun_0007",
    "Test case name": "Date formats in a sentence",
    "Input length type": "S",
    "Input": "magee upandhinaya 05/06/2001.",
    "Expected output": "මගේ උපන්දිනය 05/06/2001.",
    "Actual output": "මගේ උපන්දිනය 05/06/2001.",
    "Status": "Pass",
    "Accuracy justification/ Description of issue type": "Date format with slashes remains unchanged as expected.",
    "What is covered by the test": "· Puntuation / numbers\n· S (≤30 characters)\n· Accuracy validation"
  },
  {
    "TC ID": "Pos_Fun_0008",
    "Test case name": "Handling of Slang words",
    "Input length type": "S",
    "Input": "machan adha udhee set vemu.",
    "Expected output": "මචන් අද උදේ සෙට් වෙමු.",
    "Actual output": "මචන් අද උදේ සෙට් වෙමු.",
    "Status": "Pass",
    "Accuracy justification/ Description of issue type": "Slang word 'machan' is converted as intended.",
    "What is covered by the test": "· Slang / informal language\n · Simple sentence\n· S (≤30 characters)\n· Accuracy validation"
  },
  {
    "TC ID": "Neg_Fun_0002",
    "Test case name": "Convert sentence with URL",
    "Input length type": "M",
    "Input": "mata me link eken download karanna: https://example.com/file.pdf",
    "Expected output": "මට මේ link එකෙන් download කරන්න: https://example.com/file.pdf",
    "Actual output": "මට මෙ link එකෙන් download කරන්න: හ්ට්ට්ප්ස්://example.com/file.pdf",
    "Status": "Fail",
    "Accuracy justification/ Description of issue type": "URL https://example.com/file.pdf is not correctly converted.",
    "What is covered by the test": "· Numbers / Symbols\n· M (31-60 characters)\n· Accuracy validation"
  },
  {
    "TC ID": "Neg_Fun_0003",
    "Test case name": "Convert sentence with hashtag",
    "Input length type": "S",
    "Input": "mama #SriLanka ta aasayi",
    "Expected output": "මම #SriLanka ට ආසයි",
    "Actual output": "මම #ස්‍රිළන්ක ට ආසයි",
    "Status": "Fail",
    "Accuracy justification/ Description of issue type": "Hashtag #SriLanka is not preserved correctly.",
    "What is covered by the test": "· Numbers / Symbols\n· S (≤30 characters)\n· Accuracy validation"
  },
  {
    "TC ID": "Pos_Fun_0009",
    "Test case name": "Convert sentence with mention",
    "Input length type": "S",
    "Input": "@John kiyapan mata call karanna",
    "Expected output": "@John කියපන් මට call කරන්න",
    "Actual output": "@John කියපන් මට call කරන්න",
    "Status": "Pass",
    "Accuracy justification/ Description of issue type": "Mention @John is preserved correctly.",
    "What is covered by the test": "· Numbers / Symbols\n· S (≤30 characters)\n· Accuracy validation"
  },
  {
    "TC ID": "Pos_Fun_0010",
    "Test case name": "Convert complex interrogative sentence",
    "Input length type": "M",
    "Input": "oyaa kiyannee mokakdha? mata theerenavaa naee",
    "Expected output": "ඔයා කියන්නේ මොකක්ද? මට තේරෙනවා නෑ",
    "Actual output": "ඔයා කියන්නේ මොකක්ද? මට තේරෙනවා නෑ",
    "Status": "Pass",
    "Accuracy justification/ Description of issue type": "Complex interrogative with negation 'naee' is correctly transliterated.",
    "What is covered by the test": "· Interrogative\n· M (31-60 characters)\n· Accuracy validation"
  },
  {
    "TC ID": "Pos_Fun_0011",
    "Test case name": "Convert polite request",
    "Input length type": "S",
    "Input": "karuNaakara mata sahaya vanna",
    "Expected output": "කරුණාකර මට සහය වන්න",
    "Actual output": "කරුණාකර මට සහය වන්න",
    "Status": "Pass",
    "Accuracy justification/ Description of issue type": "Polite request marker 'karuNaakara' is correctly transliterated.",
    "What is covered by the test": "· Greeting / request / response\n· S (≤30 characters)\n· Accuracy validation"
  },
  {
    "TC ID": "Pos_Fun_0012",
    "Test case name": "Convert negative imperative",
    "Input length type": "S",
    "Input": "mata kathaa karanna epaa",
    "Expected output": "මට කතා කරන්න එපා",
    "Actual output": "මට කතා කරන්න එපා",
    "Status": "Pass",
    "Accuracy justification/ Description of issue type": "Negative imperative with 'epaa' ('don't want') is correctly converted.",
    "What is covered by the test": "· Declarative\n· S (≤30 characters)\n· Accuracy validation"
  },
  {
    "TC ID": "Pos_Fun_0013",
    "Test case name": "Convert sentence with percentage",
    "Input length type": "S",
    "Input": "maagee marks 85% yi",
    "Expected output": "මාගේ marks 85% යි",
    "Actual output": "මාගේ marks 85% යි",
    "Status": "Pass",
    "Accuracy justification/ Description of issue type": "Percentage value 85% is preserved correctly.",
    "What is covered by the test": "· Numbers / Symbols\n· S (≤30 characters)\n· Accuracy validation"
  },
  {
    "TC ID": "Pos_Fun_0014",
    "Test case name": "Convert sentence with date",
    "Input length type": "S",
    "Input": "mama 2025/01/15 venidhaa enavaa",
    "Expected output": "මම 2025/01/15 වෙනිදා එනවා ",
    "Actual output": "මම 2025/01/15 වෙනිදා එනවා ",
    "Status": "Pass",
    "Accuracy justification/ Description of issue type": "Date 2025/01/15 is preserved correctly.",
    "What is covered by the test": "· Numbers / Symbols\n· S (≤30 characters)\n· Accuracy validation"
  },
  {
    "TC ID": "Pos_Fun_0015",
    "Test case name": "Convert sentence with abbreviation",
    "Input length type": "S",
    "Input": "Dr. Silva kiyanna mata call karanna",
    "Expected output": "Dr. Silva කියන්න මට call කරන්න",
    "Actual output": "Dr. Silva කියන්න මට call කරන්න",
    "Status": "Pass",
    "Accuracy justification/ Description of issue type": "Title abbreviation 'Dr.' and name 'Silva' are preserved.",
    "What is covered by the test": "· Names / places / common English words\n· S (≤30 characters)\n· Accuracy validation"
  },
  {
    "TC ID": "Pos_Fun_0016",
    "Test case name": "Convert sentence with mixed capitalization",
    "Input length type": "S",
    "Input": "mama NETFLIX balanna kaemathi",
    "Expected output": "මම NETFLIX බලන්න කැමති",
    "Actual output": "මම NETFLIX බලන්න කැමති",
    "Status": "Pass",
    "Accuracy justification/ Description of issue type": "All-caps English word 'NETFLIX' is preserved.",
    "What is covered by the test": "· Names / places / common English words\n· S (≤30 characters)\n· Accuracy validation"
  },
  {
    "TC ID": "Pos_Fun_0017",
    "Test case name": "Convert sentence with emoji",
    "Input length type": "S",
    "Input": "mama oyaata aasayi ❤️",
    "Expected output": "මම ඔයාට ආසයි ❤️",
    "Actual output": "මම ඔයාට ආසයි ❤️",
    "Status": "Pass",
    "Accuracy justification/ Description of issue type": "Emoji ❤️ is preserved correctly.",
    "What is covered by the test": "· Numbers / Symbols\n· S (≤30 characters)\n· Accuracy validation"
  },
  {
    "TC ID": "Neg_Fun_0004",
    "Test case name": "Convert informal slang command with English abbreviation",
    "Input length type": "S",
    "Input": "mata msg ekak dhaanna",
    "Expected output": "මට msg එකක් දාන්න",
    "Actual output": "මට ම්ස්ග් එකක් දාන්න",
    "Status": "Fail",
    "Accuracy justification/ Description of issue type": "Informal slang and abbreviated word are incorrectly converted.",
    "What is covered by the test": "· Slang / informal language\n· Imperative (command) \n· S (≤30 characters)\n· Accuracy validation"
  },
  {
    "TC ID": "Neg_Fun_0005",
    "Test case name": "Fail to convert slang with excessive character repetition",
    "Input length type": "S",
    "Input": "eekanam niyamaaaaaaayiiiii",
    "Expected output": "ඒකනම් නියමයි",
    "Actual output": "ඒකනම් නියමාආආඅයීඊඉ",
    "Status": "Fail",
    "Accuracy justification/ Description of issue type": "Excessive character repetition in slang is not normalized, causing incorrect conversion.",
    "What is covered by the test": "· Slang / informal language\n· Simple sentence\n· S (≤30 characters)\n· Robustness validation"
  },
  {
    "TC ID": "Neg_Fun_0006",
    "Test case name": "Convert mixed Singlish verb phrase with partial transliteration",
    "Input length type": "S",
    "Input": "man naanna yanava",
    "Expected output": "මං නාන්න යනව",
    "Actual output": "man නාන්න යනව",
    "Status": "Fail",
    "Accuracy justification/ Description of issue type": "Meaning is correctly converted with partial English word retention.",
    "What is covered by the test": "· Mixed Singlish + English\n· Present sentence\n· S (≤30 characters)\n· Accuracy validation"
  },
  {
    "TC ID": "Neg_Fun_0007",
    "Test case name": "Fail to handle excessive spacing properly",
    "Input length type": "S",
    "Input": "mama   nuvara   yanavaa",
    "Expected output": "මම නුවර යනවා",
    "Actual output": "මම   නුවර   යනවා",
    "Status": "Fail",
    "Accuracy justification/ Description of issue type": "Excessive spacing causes formatting issues.",
    "What is covered by the test": "· Formatting (spaces / line breaks / paragraph) \n· Multiple Spaces\n· S (≤30 characters)\n· Robustness validation"
  },
  {
    "TC ID": "Neg_Fun_0008",
    "Test case name": "Fail to convert sentence with incorrect verb spelling",
    "Input length type": "S",
    "Input": "mama gaalu yanawaa",
    "Expected output": "මම ගාලු යනවා",
    "Actual output": "මම ගාලු යනwආ",
    "Status": "Fail",
    "Accuracy justification/ Description of issue type": "Incorrect verb spelling leads to inaccurate tense conversion.",
    "What is covered by the test": "· Typographical error handling\n· Present sentence\n· S (≤30 characters)\n· Robustness validation"
  },
  {
    "TC ID": "Neg_Fun_0009",
    "Test case name": "Fail to normalize mixed case Singlish input",
    "Input length type": "S",
    "Input": "MaMa GeDaRa YaNaWa",
    "Expected output": "මම ගෙදර යනවා",
    "Actual output": "මම ඟෙඪRඅ YඅණVඅඅ",
    "Status": "Fail",
    "Accuracy justification/ Description of issue type": "Random capitalization is not normalized, affecting conversion accuracy.",
    "What is covered by the test": "·Typographical errors\n· Present tense\n· S (≤30 characters)\n· Accuracy validation"
  },
  {
    "TC ID": "Pos_UI_0001",
    "Test case name": "Real-time conversion display",
    "Input length type": "S",
    "Input": "mama gedhara yanava",
    "Expected output": "මම ගෙදර යනව",
    "Actual output": "මම ගෙදර යනව",
    "Status": "Pass",
    "Accuracy justification/ Description of issue type": "Output appears immediately as user types, character-by-character or after brief delay.",
    "What is covered by the test": "· S (≤30 characters)\n· UI/UX validation"
  },
  {
    "TC ID": "Pos_UI_0002",
    "Test case name": "Clear button functionality",
    "Input length type": "S",
    "Input": "mama gamee yanavaa",
    "Expected output": "මම ගමේ යනවා ",
    "Actual output": "මම ගමේ යනවා ",
    "Status": "Pass",
    "Accuracy justification/ Description of issue type": "Clicking 'Clear' button clears both input and output fields.",
    "What is covered by the test": "· S (≤30 characters)\n· UI/UX validation"
  },
  
];

const wb = XLSX.utils.book_new();
const ws = XLSX.utils.json_to_sheet(testCases);

// Auto-size columns for better readability
const colWidths = [
  { wch: 15 },  // TC ID
  { wch: 50 },  // Test case name
  { wch: 18 },  // Input length type
  { wch: 80 },  // Input
  { wch: 80 },  // Expected output
  { wch: 80 },  // Actual output
  { wch: 10 },  // Status
  { wch: 80 },  // Accuracy justification
  { wch: 60 }   // What is covered
];
ws['!cols'] = colWidths;

XLSX.utils.book_append_sheet(wb, ws, 'TestCases');
XLSX.writeFile(wb, 'IT23156210_TestCases.xlsx');
console.log('Excel file created with 36 test cases!');