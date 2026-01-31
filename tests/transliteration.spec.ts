import { test, expect } from '@playwright/test';

test.describe('Sinhala Transliteration - Test Cases from Excel', () => {

  const testCases = [

    // ================= POSITIVE FUNCTIONAL =================
    {
      id: "Pos_Fun_0001",
      name: "Convert technical abbreviations in a sentence",
      input: "Monitor eka vaeda karanava.",
      expected: "Monitor එක වැඩ කරනව."
    },
    {
      id: "Pos_Fun_0002",
      name: "Convert currency with decimal points",
      input: "Rs. 15000.00 k venavadha?",
      expected: "Rs. 15000.00 ක් වෙනවද?"
    },
    {
      id: "Pos_Fun_0003",
      name: "Compound sentence with logical conjunction",
      input: "mama gedhara yanava, haebaeyi oyaa enavanan vitharayi",
      expected: "මම ගෙදර යනව, හැබැයි ඔයා එනවනන් විතරයි"
    },
    {
      id: "Pos_Fun_0004",
      name: "Mixed English word inside complex Sinhala sentence",
      input: "mama campus enavaa, haebaeyi oyaa enavanam vitharayi",
      expected: "මම campus එනවා, හැබැයි ඔයා එනවනම් විතරයි"
    },
    {
      id: "Pos_Fun_0005",
      name: "Handling of units of measurement",
      input: "mata parippu 500g dhenna.",
      expected: "මට පරිප්පු 500g දෙන්න"
    },
    {
      id: "Pos_Fun_0006",
      name: "Proper nouns - City names",
      input: "gaalla kiyanne lassana nagarayak.",
      expected: "ගාල්ල කියන්නෙ ලස්සන නගරයක්."
    },
    {
      id: "Pos_Fun_0007",
      name: "Date formats in a sentence",
      input: "magee upandhinaya 05/06/2001.",
      expected: "මගේ උපන්දිනය 05/06/2001."
    },
    {
      id: "Pos_Fun_0008",
      name: "Handling of Slang words",
      input: "machan adha udhee set vemu.",
      expected: "මචන් අද උදේ සෙට් වෙමු."
    },
    {
      id: "Pos_Fun_0009",
      name: "Convert sentence with mention",
      input: "@John kiyapan mata call karanna",
      expected: "@John කියපන් මට call කරන්න"
    },
    {
      id: "Pos_Fun_0010",
      name: "Convert complex interrogative sentence",
      input: "oyaa kiyannee mokakdha? mata theerenavaa naee",
      expected: "ඔයා කියන්නේ මොකක්ද? මට තේරෙනවා නෑ"
    },
    {
      id: "Pos_Fun_0011",
      name: "Convert polite request",
      input: "karuNaakara mata sahaya vanna",
      expected: "කරුණාකර මට සහය වන්න"
    },
    {
      id: "Pos_Fun_0012",
      name: "Convert negative imperative",
      input: "mata kathaa karanna epaa",
      expected: "මට කතා කරන්න එපා"
    },
    {
      id: "Pos_Fun_0013",
      name: "Convert sentence with percentage",
      input: "maagee marks 85% yi",
      expected: "මාගේ marks 85% යි"
    },
    {
      id: "Pos_Fun_0014",
      name: "Convert sentence with date",
      input: "mama 2025/01/15 venidhaa enavaa",
      expected: "මම 2025/01/15 වෙනිදා එනවා"
    },
    {
      id: "Pos_Fun_0015",
      name: "Convert sentence with abbreviation",
      input: "Dr. Silva kiyanna mata call karanna",
      expected: "Dr. Silva කියන්න මට call කරන්න"
    },
    {
      id: "Pos_Fun_0016",
      name: "Convert sentence with mixed capitalization",
      input: "mama NETFLIX balanna kaemathi",
      expected: "මම NETFLIX බලන්න කැමති"
    },
    {
      id: "Pos_Fun_0017",
      name: "Convert sentence with emoji",
      input: "mama oyaata aasayi ❤️",
      expected: "මම ඔයාට ආසයි ❤️"
    },

    // ================= NEGATIVE FUNCTIONAL =================
    {
      id: "Neg_Fun_0001",
      name: "Convert email address in a sentence",
      input: "mata email ekak dhaanavadha meekata : abc@gmail.com",
      expected: "මට email එකක් දානවද මේකට : abc@gmail.com"
    },
    {
      id: "Neg_Fun_0002",
      name: "Convert sentence with URL",
      input: "mata me link eken download karanna: https://example.com/file.pdf",
      expected: "මට මේ link එකෙන් download කරන්න: https://example.com/file.pdf"
    },
    {
      id: "Neg_Fun_0003",
      name: "Convert sentence with hashtag",
      input: "mama #SriLanka ta aasayi",
      expected: "මම #SriLanka ට ආසයි"
    },
    {
      id: "Neg_Fun_0004",
      name: "Informal slang command with English abbreviation",
      input: "mata msg ekak dhaanna",
      expected: "මට msg එකක් දාන්න"
    },
    {
      id: "Neg_Fun_0005",
      name: "Fail to handle excessive spacing properly",
      input: "eekanam niyamaaaaaaayiiiii",
      expected: "ඒකනම් නියමයි"
    },
    {
      id: "Neg_Fun_0006",
      name: "Fail to convert sentence with incorrect verb spelling",
      input: "man naanna yanava",
      expected: "මං නාන්න යනව"
    },
    {
      id: "Neg_Fun_0007",
      name: "Fail to normalize mixed case Singlish input",
      input: "mama   nuvara   yanavaa",
      expected: "මම නුවර යනවා"
    },
    {
      id: "Neg_Fun_0008",
      name: "Mixed scripts without Singlish",
      input: "mama gaalu yanawaa",
      expected: "මම ගාලු යනවා"
    },
    {
      id: "Neg_Fun_0009",
      name: "Fail to normalize mixed case Singlish input",
      input: "MaMa GeDaRa YaNaWa",
      expected: "මම ගෙදර යනවා"
    },
    // ================= UI TESTS =================
    {
      id: "Pos_UI_0001",
      name: "Real-time conversion display",
      input: "mama gedhara yanava",
      expected: "මම ගෙදර යනව"
    },
    {
      id: "Pos_UI_0002",
      name: "Clear button functionality",
      input: "mama gamee yanavaa",
      expected: "මම ගමේ යනවා "
    }
  ];

  for (const tc of testCases) {
    test(`${tc.id} - ${tc.name}`, async ({ page }) => {

      await page.goto('https://www.swifttranslator.com/');

      const inputSelector = 'textarea[placeholder="Input Your Singlish Text Here."]';
      const inputArea = page.locator(inputSelector);
      const outputBox = page.locator('.card:has-text("Sinhala") .bg-slate-50');

      await inputArea.fill('');
      await inputArea.type(tc.input, { delay: 30 });

      if (tc.id === "Pos_UI_0002") {
        await page.getByRole('button', { name: /clear/i }).click();
        await expect(outputBox).toHaveText('');
        return;
      }

      await expect(outputBox).toContainText(tc.expected, { timeout: 10000 });
    });
  }

});
