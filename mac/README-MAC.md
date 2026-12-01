# V-thoeurn (Quick Format) — កំណែ MacBook Pro M1 & Cross-Platform

កំណែនេះជា **Office.js Add-in** ដែលមានមុខងារពេញលេញសម្រាប់ **Microsoft Word លើ MacBook Pro M1 (macOS)**, Windows, និង Word Online៖
1. **គម្លាតតួអក្សរ (`±0.1 pt`, `±0.2 pt`, `±0.5 pt`, `0 pt`, បញ្ចូលលេខ `pt`)**
2. **គម្លាតកថាខណ្ឌ & តម្រឹមសងខាង (`Smart Justify`)** — ប្រើ `Intl.Segmenter("km")` ដែលមានស្រាប់ក្នុង macOS + ក្បួនបំបែកព្យាង្គខ្មែរសុវត្ថិភាព + កែ `Shift+Enter` + លុបបន្ទាត់ក្រហម (`noProof`)
3. **គម្លាតបន្ទាត់ (`1.0`, `1.15`, `1.25`, `1.5`, `2.0`)**
4. **សម្អាត Format AI (`លុប Format AI`)** — លុប Background Shading, Highlight, Hyperlink, Markdown (`**`, `###`, `` ` ``), អក្សរលាក់, `—` ដោយ **រក្សាពណ៌អក្សរ, Bold, Shapes, Charts, Flowchart, និង Equations ដដែល**
5. **គណិតវិទ្យា & វិទ្យាសាស្ត្រ (`Math AI`)** — បម្លែង LaTeX (`$...$`, `$$...$$`, `\frac`, `\sqrt`, `\underbrace`, `\sum`, `\int`, Matrix, `\ce{...}`) ទៅជា **Word Equation OMML ដើម**
6. **មាតិកាស្វ័យប្រវត្តិ (`Auto TOC`)** — ស្វែងរកក្បាល់ៗ (`ជំពូក ...`, `២-១ ...`, `២.១ ...`, `២.១.១ ...`) បន្ថែម/ដកកម្រិត និង Update មាតិកា
7. **រចនា & ក្រាហ្វិក (`Visual Pro`)** — ទម្រង់ទាំង ៣២ ម៉ូដ (Flowcharts, Decision, Timeline, Comparison, Hierarchy, Cycle, Pyramid, 6 Charts, Shapes/Callouts, 8 Vector Icon Badges, 5 WordArt)
8. **មុខងារថ្មី (v13)៖ Cloud Auto-Update & Logo/Icons គ្រប់មុខងារ៖**
   - **Cloud Auto-Update:** ប្រើ GitHub Pages (`https://venengchanthoeurn-a11y.github.io/vthoeurn-quick-format/mac/`) — ដំឡើងម្តងគត់ដោយគ្មានបាច់បើក Python Server ឬបញ្ចូល Password MacBook ទៀតទេ! រាល់ពេល Update ថ្មី MacBook នឹងទាញយកដោយស្វ័យប្រវត្តិពេលបើក Word ឬចុច `↻ Update`។
   - **Vector SVG Logos/Icons** នៅលើគ្រប់ផ្នែក (Sections) និងគ្រប់ប៊ូតុងមុខងារទាំងអស់។
   - **Paste ស្អាត (Web/PDF) & តភ្ជាប់បន្ទាត់ដាច់ (PDF)** និង `KhmerWordSegmenter` ការពារជើងព្យញ្ជនៈ `\u17D2` និងស្រៈ។
   - **ទំព័រ & Section Breaks៖** លេខទំព័រ ៣ ផ្នែក (`គម្រប | i, ii | 1, 2`), បំបែក Section + ផ្តាច់ Link, និងធ្វើទំព័រផ្តេកតែ ១ ទំព័រ (`Landscape`)។
   - **រូបភាព & តារាង៖** `In Line`, `Top & Bottom`, `Square + Lock`, `Fit to Page`, និងតារាងឆ្លងទំព័រ (`Repeat Header Row` + `cantSplit`)។
   - **មាតិកា & លេខរៀង៖** បម្លែងក្បាល់ៗទៅ `Heading 1–4 Styles`, ជួសជុល `Indent` លេខរៀង, `Restart List`។
   - **ខ្មែរ & ឯកសារធំ៖** ផ្គូផ្គង Font ខ្មែរ + អង់គ្លេស ជាមួយគម្លាតបន្ទាត់ថេរ (`Exactly 18/20pt`), បង្រួមទំហំរូបភាព (`Compress Images`), និងបិទ Spell Check ខ្មែរដើម្បីបង្កើនល្បឿន។

---

## របៀបដំឡើងលើ MacBook Pro M1
### ជំហានទី ១៖ ចម្លងថត `VthoeurnQuickFormatMac` ទៅលើ MacBook Pro M1
ដាក់ថតនេះនៅទីតាំងថេរ (ឧទាហរណ៍ `/Applications/VthoeurnQuickFormatMac` ឬ `~/Documents/VthoeurnQuickFormatMac`)។

### ជំហានទី ២៖ បើកសិទ្ធិដំណើរការ Script (Terminal លើ Mac)
បើក **Terminal** រួចវាយ៖
```bash
cd ~/Documents/VthoeurnQuickFormatMac
chmod +x Install-Mac.command Start-Server-Mac.command Uninstall-Mac.command server.py
./Install-Mac.command
```
*(វានឹងចម្លង `manifest.xml` ចូល `~/Library/Containers/com.microsoft.Word/Data/Documents/wef/` បង្កើត SSL Certificate សម្រាប់ `https://localhost:3456` និងដាក់ LaunchAgent ឱ្យដំណើរការស្វ័យប្រវត្តិរាល់ពេលបើក Mac។)*

### ជំហានទី ៣៖ បើក Microsoft Word លើ Mac
1. បើក **Microsoft Word**។
2. នៅលើ **Home** tab ផ្នែកខាងស្តាំ អ្នកនឹងឃើញប៊ូតុង **`Quick Format`** (ឬចូល **Insert → Add-ins → My Add-ins → V-thoeurn (Quick Format)**)។
3. ចុចលើវា ដើម្បីបើកផ្ទាំង **`V-thoeurn (Quick Format)`** នៅខាងស្តាំអេក្រង់។

---

## ជម្រើស Hosting អនឡាញ (មិនបាច់បើក Local Server)
អ្នកក៏អាចបង្ហោះឯកសារក្នុងថតនេះទៅលើ **GitHub Pages / Netlify / Cloudflare Pages** (HTTPS) រួចប្តូរ `https://localhost:3456` ក្នុង `manifest.xml` ទៅជា URL របស់អ្នក ហើយចម្លង `manifest.xml` ចូលថត `wef` ដូចខាងលើ — នោះ MacBook នឹងប្រើបានគ្រប់ពេលដោយមិនបាច់ Run `server.py` ឡើយ។
