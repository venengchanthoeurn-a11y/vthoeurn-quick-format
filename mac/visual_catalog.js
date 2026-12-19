/* global Office, PowerPoint, Word, VthoeurnOoxml */
(function (global) {
  "use strict";

  function bgrToCss(bgr) {
    const r = bgr & 0xFF;
    const g = (bgr >> 8) & 0xFF;
    const b = (bgr >> 16) & 0xFF;
    return "#" + [r, g, b].map(x => x.toString(16).padStart(2, "0")).join("").toUpperCase();
  }

  // Exact parity catalog: 7+30 SmartArt, 6+30 Charts, 6+50 Shapes, 8+40 Icons, 5+30 Editable WordArt = 212 templates
  const ITEMS = [
    // === EXISTING 7 SMARTARTS ===
    { id: "btnDiagFlow4", kind: "smartart", cat: "process", label: "លំហូរ ៤ ជំហាន", layout: "chevron3", c1: 0x8B4A1B, c2: 0xB86E14, c3: 0x8F7E00, c4: 0x438D1F, title: "លំហូរ ៤ ជំហាន", items: ["រៀបចំផែនការ", "ប្រមូលទិន្នន័យ", "វិភាគលទ្ធផល", "សរុបសេចក្តី"] },
    { id: "btnDiagDecision", kind: "smartart", cat: "process", label: "គំនូសតាងសម្រេចចិត្ត", layout: "dualDecision", c1: 0x8B4A1B, c2: 0x438D1F, c3: 0x2B2BD1, c4: 0x0E99E6, title: "ត្រឹមត្រូវ?", items: ["ពិនិត្យទិន្នន័យ", "បញ្ចប់ (បាទ/ចាស)", "កែតម្រូវឡើងវិញ"] },
    { id: "btnDiagTimeline", kind: "smartart", cat: "timeline", label: "Timeline Roadmap", layout: "roadmapQ4", c1: 0x8B4A1B, c2: 0xC46218, c3: 0x8F7E00, c4: 0x438D1F, title: "Timeline", items: ["ដំណាក់កាល ១", "ដំណាក់កាល ២", "ដំណាក់កាល ៣", "ដំណាក់កាល ៤"] },
    { id: "btnDiagCompare", kind: "smartart", cat: "matrix", label: "ប្រៀបធៀប ២ ចំណុច", layout: "compare3", c1: 0x438D1F, c2: 0xC46218, c3: 0x8B4A1B, c4: 0x0E99E6, title: "ប្រៀបធៀប", items: ["ចំណុចខ្លាំង / គុណសម្បត្តិ", "ចំណុចប្រឈម / គុណវិបត្តិ"] },
    { id: "btnSmartOrg", kind: "smartart", cat: "hierarchy", label: "Hierarchy Org Chart", layout: "orgExt", c1: 0x8B4A1B, c2: 0xD46C1E, c3: 0x438D1F, c4: 0x8A880E, title: "ប្រធាន / នាយក", items: ["ផ្នែកទី ១", "ផ្នែកទី ២", "ក្រុម ១", "ក្រុម ២", "ក្រុម ៣", "ក្រុម ៤"] },
    { id: "btnSmartCycle", kind: "smartart", cat: "hierarchy", label: "វដ្តដំណើរការ Cycle", layout: "cycle5", c1: 0x8B4A1B, c2: 0xD46C1E, c3: 0x8A880E, c4: 0x438D1F, title: "វដ្តការងារ", items: ["ផែនការ", "អនុវត្ត", "ត្រួតពិនិត្យ", "កែលម្អ"] },
    { id: "btnSmartPyramid", kind: "smartart", cat: "hierarchy", label: "ពីរ៉ាមីត Pyramid", layout: "funnel5", c1: 0x8B4A1B, c2: 0xC46218, c3: 0x438D1F, c4: 0x0E99E6, title: "ពីរ៉ាមីត", items: ["គោលដៅកំពូល", "យុទ្ធសាស្ត្រ", "មូលដ្ឋានគ្រឹះ"] },

    // === 30 NEW SMARTARTS ===
    { id: "sa_chevron3", kind: "smartart", cat: "process", label: "១. ដំណើរការ ៣ ជំហាន", layout: "chevron3", c1: 0x8B4A1B, c2: 0xB86E14, c3: 0x438D1F, c4: 0x0E99E6, title: "ចាប់ផ្តើម", items: ["១. រៀបចំ", "២. អនុវត្ត", "៣. បញ្ចប់"] },
    { id: "sa_chevron5", kind: "smartart", cat: "process", label: "២. ដំណើរការ ៥ ជំហាន", layout: "chevron5", c1: 0x8B4A1B, c2: 0xB86E14, c3: 0x8F7E00, c4: 0x438D1F, title: "លំហូរ ៥ ជំហាន", items: ["ផែនការ", "ប្រមូលទិន្នន័យ", "វិភាគ", "អភិវឌ្ឍ", "វាយតម្លៃ"] },
    { id: "sa_vertFlow4", kind: "smartart", cat: "process", label: "៣. លំហូរបញ្ឈរ ៤ ជំហាន", layout: "vertFlow4", c1: 0x763E18, c2: 0xD46C1E, c3: 0x8A880E, c4: 0x3A8B22, title: "លំហូរបញ្ឈរ", items: ["ជំហានទី ១៖ កំណត់គោលដៅ", "ជំហានទី ២៖ ស្រាវជ្រាវឯកសារ", "ជំហានទី ៣៖ វិភាគទិន្នន័យ", "ជំហានទី ៤៖ សរុបលទ្ធផល"] },
    { id: "sa_dualDecision", kind: "smartart", cat: "process", label: "៤. មែកធាងសម្រេចចិត្ត", layout: "dualDecision", c1: 0x8B4A1B, c2: 0x438D1F, c3: 0x2B2BD1, c4: 0x0E99E6, title: "លក្ខខណ្ឌ?", items: ["ពិនិត្យលក្ខខណ្ឌ", "ជម្រើស A (ត្រឹមត្រូវ)", "ជម្រើស B (កែសម្រួល)", "អនុម័តផ្លូវការ"] },
    { id: "sa_swimlane2", kind: "smartart", cat: "process", label: "៥. Swimlane ២ ក្រុម", layout: "swimlane2", c1: 0x8B4A1B, c2: 0x0E99E6, c3: 0x438D1F, c4: 0xC46218, title: "តួនាទីការងារ", items: ["ផ្នែករដ្ឋបាល", "ទទួលសំណើ", "ផ្នែកបច្ចេកទេស", "អនុម័ត"] },
    { id: "sa_feedbackLoop", kind: "smartart", cat: "process", label: "៦. វដ្តកែលម្អបន្ត", layout: "feedbackLoop", c1: 0x8B4A1B, c2: 0xD46C1E, c3: 0x438D1F, c4: 0x8A880E, title: "វដ្តកែលម្អ", items: ["បញ្ចូលទិន្នន័យ", "ដំណើរការ", "លទ្ធផល", "មតិកែលម្អ"] },
    { id: "sa_ipo", kind: "smartart", cat: "process", label: "៧. Input → Process → Output", layout: "ipo", c1: 0x8B4A1B, c2: 0xC46218, c3: 0x438D1F, c4: 0x0E99E6, title: "IPO", items: ["ធាតុចូល (Input)", "ដំណើរការ (Process)", "លទ្ធផល (Output)"] },
    { id: "sa_pdca", kind: "smartart", cat: "process", label: "៨. វដ្ត PDCA", layout: "pdca", c1: 0x8B4A1B, c2: 0xD46C1E, c3: 0x438D1F, c4: 0xB83E74, title: "PDCA", items: ["Plan (ផែនការ)", "Do (អនុវត្ត)", "Check (ត្រួតពិនិត្យ)", "Act (កែលម្អ)"] },
    { id: "sa_vTimeline5", kind: "smartart", cat: "timeline", label: "៩. Timeline បញ្ឈរ ៥ ចំណុច", layout: "vTimeline5", c1: 0x8B4A1B, c2: 0xD46C1E, c3: 0x8A880E, c4: 0x438D1F, title: "ផែនការ", items: ["២០២២៖ ចាប់ផ្តើម", "២០២៣៖ ស្រាវជ្រាវ", "២០២៤៖ សាកល្បង", "២០២៥៖ ពង្រីក", "២០២៦៖ សម្រេចផល"] },
    { id: "sa_roadmapQ4", kind: "smartart", cat: "timeline", label: "១០. ផែនទី Q1–Q4", layout: "roadmapQ4", c1: 0x8B4A1B, c2: 0xD46C1E, c3: 0x8A880E, c4: 0x438D1F, title: "Q1-Q4", items: ["ត្រីមាសទី ១ (Q1)", "ត្រីមាសទី ២ (Q2)", "ត្រីមាសទី ៣ (Q3)", "ត្រីមាសទី ៤ (Q4)"] },
    { id: "sa_gantt4", kind: "smartart", cat: "timeline", label: "១១. តារាង Gantt ៤ ដំណាក់", layout: "gantt4", c1: 0x8B4A1B, c2: 0xD46C1E, c3: 0x438D1F, c4: 0xB83E74, title: "Gantt", items: ["សិក្សាគម្រោង", "រចនាប្រព័ន្ធ", "សាងសង់", "ប្រគល់ទទួល"] },
    { id: "sa_altTimeline", kind: "smartart", cat: "timeline", label: "១២. Timeline ឆ្លាស់", layout: "altTimeline", c1: 0x8B4A1B, c2: 0xC46218, c3: 0x8A880E, c4: 0x438D1F, title: "ព្រឹត្តិការណ៍", items: ["ឆ្នាំ ២០២៣", "ឆ្នាំ ២០២៤", "ឆ្នាំ ២០២៥", "ឆ្នាំ ២០២៦"] },
    { id: "sa_evolution", kind: "smartart", cat: "timeline", label: "១៣. ការវិវត្តជាជំហាន", layout: "evolution", c1: 0x763E18, c2: 0xD46C1E, c3: 0x8A880E, c4: 0x438D1F, title: "ការវិវត្ត", items: ["កម្រិតដំបូង", "កម្រិតកណ្តាល", "កម្រិតខ្ពស់", "កម្រិតជំនាញ"] },
    { id: "sa_sprintPlan", kind: "smartart", cat: "timeline", label: "១៤. ផែនការ ៤ សប្តាហ៍", layout: "sprintPlan", c1: 0x8B4A1B, c2: 0xD46C1E, c3: 0x438D1F, c4: 0xB83E74, title: "4 Weeks", items: ["សប្តាហ៍ទី ១", "សប្តាហ៍ទី ២", "សប្តាហ៍ទី ៣", "សប្តាហ៍ទី ៤"] },
    { id: "sa_compare3", kind: "smartart", cat: "matrix", label: "១៥. ប្រៀបធៀប ៣ ជម្រើស", layout: "compare3", c1: 0x8B4A1B, c2: 0x438D1F, c3: 0xC46218, c4: 0x0E99E6, title: "ប្រៀបធៀប", items: ["ជម្រើស A (មូលដ្ឋាន)", "ជម្រើស B (ស្តង់ដារ)", "ជម្រើស C (ពិសេស)"] },
    { id: "sa_swot", kind: "smartart", cat: "matrix", label: "១៦. តារាងវិភាគ SWOT 2×2", layout: "swot", c1: 0x438D1F, c2: 0x2B2BD1, c3: 0xD46C1E, c4: 0x8B4A1B, title: "SWOT", items: ["ចំណុចខ្លាំង (S)", "ចំណុចខ្សោយ (W)", "ឱកាស (O)", "ការគំរាមកំហែង (T)"] },
    { id: "sa_priorityMatrix", kind: "smartart", cat: "matrix", label: "១៧. តារាងអាទិភាព 2×2", layout: "priorityMatrix", c1: 0x438D1F, c2: 0xD46C1E, c3: 0x8A880E, c4: 0x555555, title: "អាទិភាព", items: ["សំខាន់ & បន្ទាន់", "សំខាន់ & មិនបន្ទាន់", "មិនសំខាន់ & បន្ទាន់", "មិនសំខាន់ & មិនបន្ទាន់"] },
    { id: "sa_fishbone", kind: "smartart", cat: "matrix", label: "១៨. ដ្យាក្រាមឆ្អឹងត្រី", layout: "fishbone", c1: 0x8B4A1B, c2: 0xD46C1E, c3: 0x438D1F, c4: 0xB83E74, title: "បញ្ហាចម្បង", items: ["មនុស្ស", "វិធីសាស្ត្រ", "សម្ភារៈ", "បរិស្ថាន"] },
    { id: "sa_prosCons", kind: "smartart", cat: "matrix", label: "១៩. គុណសម្បត្តិ-វិបត្តិ", layout: "prosCons", c1: 0x438D1F, c2: 0x2B2BD1, c3: 0x8B4A1B, c4: 0x0E99E6, title: "វាយតម្លៃ", items: ["គុណសម្បត្តិ", "គុណវិបត្តិ", "សន្និដ្ឋានរួម"] },
    { id: "sa_4pillars", kind: "smartart", cat: "matrix", label: "២០. សសរស្តម្ភ ៤ (4 Pillars)", layout: "pillars4", c1: 0x8B4A1B, c2: 0xD46C1E, c3: 0x8A880E, c4: 0x438D1F, title: "សសរស្តម្ភ", items: ["សសរស្តម្ភ ១", "សសរស្តម្ភ ២", "សសរស្តម្ភ ៣", "សសរស្តម្ភ ៤"] },
    { id: "sa_gapBridge", kind: "smartart", cat: "matrix", label: "២១. ស្ពានភ្ជាប់គម្លាត", layout: "gapBridge", c1: 0x555555, c2: 0xD46C1E, c3: 0x438D1F, c4: 0x8B4A1B, title: "ដំណោះស្រាយ", items: ["បច្ចុប្បន្ន", "សកម្មភាព", "អនាគត"] },
    { id: "sa_hubSpoke", kind: "smartart", cat: "matrix", label: "២២. Mindmap ៦ មែក", layout: "hubSpoke", c1: 0x8B4A1B, c2: 0xD46C1E, c3: 0x438D1F, c4: 0xB83E74, title: "ប្រធានបទសំខាន់", items: ["ផ្នែក ១", "ផ្នែក ២", "ផ្នែក ៣", "ផ្នែក ៤", "ផ្នែក ៥", "ផ្នែក ៦"] },
    { id: "sa_orgExt", kind: "smartart", cat: "hierarchy", label: "២៣. រចនាសម្ព័ន្ធ ៣ ថ្នាក់", layout: "orgExt", c1: 0x8B4A1B, c2: 0xD46C1E, c3: 0x438D1F, c4: 0x8A880E, title: "នាយក / ប្រធាន", items: ["អនុប្រធាន ១", "អនុប្រធាន ២", "ក្រុម ១", "ក្រុម ២", "ក្រុម ៣", "ក្រុម ៤"] },
    { id: "sa_funnel5", kind: "smartart", cat: "hierarchy", label: "២៤. Funnel ៥ ដំណាក់", layout: "funnel5", c1: 0x8B4A1B, c2: 0xD46C1E, c3: 0x0E99E6, c4: 0x438D1F, title: "Funnel", items: ["១. ទាក់ទាញ (100%)", "២. ចាប់អារម្មណ៍ (75%)", "៣. ពិចារណា (50%)", "៤. សម្រេចចិត្ត (25%)", "៥. ជោគជ័យ (10%)"] },
    { id: "sa_invPyramid", kind: "smartart", cat: "hierarchy", label: "២៥. ពីរ៉ាមីតបញ្ច្រាស", layout: "invPyramid", c1: 0x8B4A1B, c2: 0xD46C1E, c3: 0x8A880E, c4: 0x438D1F, title: "ច្រោះគុណភាព", items: ["កម្រិត ១ (ទូលាយ)", "កម្រិត ២", "កម្រិត ៣", "កម្រិត ៤ (ស្នូល)"] },
    { id: "sa_cycle5", kind: "smartart", cat: "hierarchy", label: "២៦. វដ្តដំណើរការ ៥", layout: "cycle5", c1: 0x8B4A1B, c2: 0xD46C1E, c3: 0x8A880E, c4: 0x438D1F, title: "វដ្ត ៥ ជំហាន", items: ["១. ផ្តើម", "២. រៀបចំ", "៣. អនុវត្ត", "៤. ត្រួតពិនិត្យ", "៥. កែលម្អ"] },
    { id: "sa_venn3", kind: "smartart", cat: "hierarchy", label: "២៧. Venn ៣ រង្វង់", layout: "venn3", c1: 0x8B4A1B, c2: 0x438D1F, c3: 0xD46C1E, c4: 0x0E99E6, title: "ប្រសព្វ", items: ["ចំណេះដឹង", "ជំនាញ", "បទពិសោធន៍"] },
    { id: "sa_venn2", kind: "smartart", cat: "hierarchy", label: "២៨. Venn ២ រង្វង់", layout: "venn2", c1: 0x8B4A1B, c2: 0x438D1F, c3: 0x0E99E6, c4: 0xD46C1E, title: "សមាហរណកម្ម", items: ["ទ្រឹស្តី (Theory)", "អនុវត្ត (Practice)"] },
    { id: "sa_onion4", kind: "smartart", cat: "hierarchy", label: "២៩. រង្វង់ស្រទាប់ ៤ ជាន់", layout: "onion4", c1: 0xE6D3C3, c2: 0xC49A6C, c3: 0xD46C1E, c4: 0x8B4A1B, title: "គោលដៅ", items: ["បរិយាកាស", "សហគមន៍", "ស្ថាប័ន", "បុគ្គលស្នូល"] },
    { id: "sa_staircase4", kind: "smartart", cat: "hierarchy", label: "៣០. ជណ្តើរកំណើន ៤ កាំ", layout: "staircase4", c1: 0x8B4A1B, c2: 0xD46C1E, c3: 0x8A880E, c4: 0x438D1F, title: "កំណើន", items: ["កម្រិត ១", "កម្រិត ២", "កម្រិត ៣", "កម្រិត ៤"] },

    // === EXISTING 6 CHARTS ===
    { id: "btnChartColumn", kind: "chart", cat: "colbar", base: "btnChartColumn", ctype: "col", label: "Column", c1: 0x8B4A1B, c2: 0x0E99E6, c3: 0x438D1F, title: "របាយការណ៍ប្រៀបធៀបទិន្នន័យ" },
    { id: "btnChartBar", kind: "chart", cat: "colbar", base: "btnChartBar", ctype: "bar", label: "Bar", c1: 0x8B4A1B, c2: 0x0E99E6, c3: 0x438D1F, title: "លទ្ធផលតាមផ្នែក" },
    { id: "btnChartLine", kind: "chart", cat: "linearea", base: "btnChartLine", ctype: "line", label: "Line", c1: 0xD46C1E, c2: 0x0E99E6, c3: 0x438D1F, title: "និន្នាការកំណើនប្រចាំឆ្នាំ" },
    { id: "btnChartDonut", kind: "chart", cat: "pieradar", base: "btnChartDonut", ctype: "donut", label: "Donut %", c1: 0x8B4A1B, c2: 0x0E99E6, c3: 0x438D1F, title: "សមាមាត្រភាគរយ (%)" },
    { id: "btnChartPie", kind: "chart", cat: "pieradar", base: "btnChartPie", ctype: "pie", label: "Pie %", c1: 0x8B4A1B, c2: 0x0E99E6, c3: 0x438D1F, title: "ការបែងចែកភាគរយ (%)" },
    { id: "btnChartRadar", kind: "chart", cat: "pieradar", base: "btnChartRadar", ctype: "radar", label: "Radar", c1: 0xD46C1E, c2: 0x8B4A1B, c3: 0x438D1F, title: "ការវាយតម្លៃសមត្ថភាព" },

    // === 30 NEW CHARTS ===
    { id: "ch_colStacked", kind: "chart", cat: "colbar", base: "btnChartColumn", ctype: "colStacked", label: "១. Stacked Column", c1: 0x8B4A1B, c2: 0xD46C1E, c3: 0x438D1F, title: "របាយការណ៍ប្រចាំត្រីមាស (Stacked)" },
    { id: "ch_colPct100", kind: "chart", cat: "colbar", base: "btnChartColumn", ctype: "colPct100", label: "២. 100% Stacked Column", c1: 0x8B4A1B, c2: 0x0E99E6, c3: 0x438D1F, title: "សមាមាត្រភាគរយ 100%" },
    { id: "ch_col3D", kind: "chart", cat: "colbar", base: "btnChartColumn", ctype: "col3D", label: "៣. 3D Clustered Column", c1: 0x8B4A1B, c2: 0xD46C1E, c3: 0x8A880E, title: "ទិន្នន័យប្រៀបធៀប 3D" },
    { id: "ch_barStacked", kind: "chart", cat: "colbar", base: "btnChartBar", ctype: "barStacked", label: "៤. Stacked Bar", c1: 0x8B4A1B, c2: 0xD46C1E, c3: 0x438D1F, title: "ការវិភាគតាមផ្នែក (Stacked Bar)" },
    { id: "ch_barPct100", kind: "chart", cat: "colbar", base: "btnChartBar", ctype: "barPct100", label: "៥. 100% Stacked Bar", c1: 0x438D1F, c2: 0xD46C1E, c3: 0x8B4A1B, title: "ភាគរយតាមផ្នែក 100%" },
    { id: "ch_barProgress", kind: "chart", cat: "colbar", base: "btnChartBar", ctype: "progress", label: "៦. Progress Bar %", c1: 0x438D1F, c2: 0x0E99E6, c3: 0x8B4A1B, title: "ភាគរយវឌ្ឍនភាពការងារ (%)" },
    { id: "ch_colMulti", kind: "chart", cat: "colbar", base: "btnChartColumn", ctype: "col", label: "៧. Multi-Series Column", c1: 0x8B4A1B, c2: 0xB83E74, c3: 0x438D1F, title: "ប្រៀបធៀបទិន្នន័យ ៣ ឆ្នាំ" },
    { id: "ch_barDiverge", kind: "chart", cat: "colbar", base: "btnChartBar", ctype: "diverge", label: "៨. Diverging Bar (+/-)", c1: 0x438D1F, c2: 0x2B2BD1, c3: 0x8B4A1B, title: "អត្រាកំណើន និងថយចុះ" },

    { id: "ch_lineSmooth", kind: "chart", cat: "linearea", base: "btnChartLine", ctype: "lineSmooth", label: "៩. Smooth Curve Line", c1: 0xD46C1E, c2: 0x8B4A1B, c3: 0x438D1F, title: "និន្នាការកំណើនរលោង" },
    { id: "ch_lineMarkers", kind: "chart", cat: "linearea", base: "btnChartLine", ctype: "lineMarkers", label: "១០. Line with Markers", c1: 0x8B4A1B, c2: 0x0E99E6, c3: 0x438D1F, title: "ទិន្នន័យប្រចាំខែ (Markers)" },
    { id: "ch_lineMulti", kind: "chart", cat: "linearea", base: "btnChartLine", ctype: "lineMulti", label: "១១. Multi-Line Trend", c1: 0x8B4A1B, c2: 0xD46C1E, c3: 0x438D1F, title: "ប្រៀបធៀបនិន្នាការច្រើនខ្សែ" },
    { id: "ch_area", kind: "chart", cat: "linearea", base: "btnChartLine", ctype: "area", label: "១២. Area Chart", c1: 0xD46C1E, c2: 0x8B4A1B, c3: 0x438D1F, title: "បរិមាណកំណើន (Area Chart)" },
    { id: "ch_areaStacked", kind: "chart", cat: "linearea", base: "btnChartLine", ctype: "areaStacked", label: "១៣. Stacked Area", c1: 0x8B4A1B, c2: 0xD46C1E, c3: 0x438D1F, title: "ការរួមចំណែកតាមផ្នែក" },
    { id: "ch_areaPct100", kind: "chart", cat: "linearea", base: "btnChartLine", ctype: "area", label: "១៤. 100% Stacked Area", c1: 0x8B4A1B, c2: 0x0E99E6, c3: 0x438D1F, title: "សមាមាត្រភាគរយតាមពេលវេលា" },
    { id: "ch_lineForecast", kind: "chart", cat: "linearea", base: "btnChartLine", ctype: "lineForecast", label: "១៥. Forecast Line", c1: 0x438D1F, c2: 0x0E99E6, c3: 0x8B4A1B, title: "ការព្យាករណ៍ទិន្នន័យអនាគត" },

    { id: "ch_pieExploded", kind: "chart", cat: "pieradar", base: "btnChartPie", ctype: "pieExploded", label: "១៦. Exploded Pie %", c1: 0x8B4A1B, c2: 0x0E99E6, c3: 0x438D1F, title: "ការបែងចែកភាគរយសំខាន់ៗ" },
    { id: "ch_pie3D", kind: "chart", cat: "pieradar", base: "btnChartPie", ctype: "pieExploded", label: "១៧. 3D Pie Chart %", c1: 0x8B4A1B, c2: 0xD46C1E, c3: 0x438D1F, title: "ក្រាហ្វិកផ្លិត 3D (%)" },
    { id: "ch_pieOfPie", kind: "chart", cat: "pieradar", base: "btnChartPie", ctype: "pie", label: "១៨. Pie of Pie %", c1: 0x8B4A1B, c2: 0xD46C1E, c3: 0x8A880E, title: "ការវិភាគចំណែកលម្អិត (%)" },
    { id: "ch_donutThin", kind: "chart", cat: "pieradar", base: "btnChartDonut", ctype: "donutThin", label: "១៩. Thin Ring Donut %", c1: 0x438D1F, c2: 0xD46C1E, c3: 0x8B4A1B, title: "សមាមាត្ររង្វង់ទំនើប (%)" },
    { id: "ch_radarFilled", kind: "chart", cat: "pieradar", base: "btnChartRadar", ctype: "radarFilled", label: "២០. Filled Radar", c1: 0xD46C1E, c2: 0x8B4A1B, c3: 0x438D1F, title: "ការវាយតម្លៃសមត្ថភាព ៥ ផ្នែក" },
    { id: "ch_radarMarkers", kind: "chart", cat: "pieradar", base: "btnChartRadar", ctype: "radar", label: "២១. Radar Markers", c1: 0x8B4A1B, c2: 0xB83E74, c3: 0x438D1F, title: "ពិន្ទុគុណភាពតាមសូចនាករ" },

    { id: "ch_scatter", kind: "chart", cat: "scattercombo", base: "btnChartLine", ctype: "scatter", label: "២២. XY Scatter Plot", c1: 0x8B4A1B, c2: 0xD46C1E, c3: 0x438D1F, title: "ទំនាក់ទំនងអថេរ (Scatter X-Y)" },
    { id: "ch_scatterSmooth", kind: "chart", cat: "scattercombo", base: "btnChartLine", ctype: "lineSmooth", label: "២៣. Scatter Smooth", c1: 0xD46C1E, c2: 0x438D1F, c3: 0x8B4A1B, title: "ខ្សែកោងទំនាក់ទំនង (Smooth)" },
    { id: "ch_bubble", kind: "chart", cat: "scattercombo", base: "btnChartColumn", ctype: "bubble", label: "២៤. Bubble Chart 3D", c1: 0x8B4A1B, c2: 0x0E99E6, c3: 0x438D1F, title: "ការវិភាគទំហំ និងប្រសិទ្ធភាព" },
    { id: "ch_comboColLine", kind: "chart", cat: "scattercombo", base: "btnChartColumn", ctype: "combo", label: "២៥. Combo Col + Line", c1: 0x8B4A1B, c2: 0x0E99E6, c3: 0x438D1F, title: "បរិមាណ និងអត្រាកំណើន (%)" },

    { id: "ch_kpiGauge", kind: "chart", cat: "kpi", base: "btnChartDonut", ctype: "gauge", label: "២៦. KPI Gauge (82%)", c1: 0x438D1F, c2: 0x0E99E6, c3: 0x2B2BD1, title: "សូចនាករសម្រេចបាន (82%)" },
    { id: "ch_waterfall", kind: "chart", cat: "kpi", base: "btnChartColumn", ctype: "waterfall", label: "២៧. Waterfall Chart", c1: 0x8B4A1B, c2: 0x438D1F, c3: 0x2B2BD1, title: "លំហូរចំណូល-ចំណាយ (Waterfall)" },
    { id: "ch_chartFunnel", kind: "chart", cat: "kpi", base: "btnChartBar", ctype: "funnel", label: "២៨. Funnel Conversion", c1: 0x8B4A1B, c2: 0xD46C1E, c3: 0x438D1F, title: "អត្រាបម្លែងតាមដំណាក់កាល" },
    { id: "ch_bullet", kind: "chart", cat: "kpi", base: "btnChartBar", ctype: "bullet", label: "២៩. Bullet Target", c1: 0x8B4A1B, c2: 0x438D1F, c3: 0x0E99E6, title: "លទ្ធផលជាក់ស្តែង ធៀបនឹងគោលដៅ" },
    { id: "ch_kpiDash3", kind: "chart", cat: "kpi", base: "btnChartColumn", ctype: "kpiDash", label: "៣០. 3-Metric KPI Dash", c1: 0x8B4A1B, c2: 0x438D1F, c3: 0x0E99E6, title: "សង្ខេបសូចនាករ KPI សំខាន់ៗ" },

    // === EXISTING 6 SHAPES ===
    { id: "btnShapeBanner", kind: "shape", cat: "banners", layout: "banner", label: "Navy & Gold Banner", c1: 0x5E2E0F, c2: 0x1E9EE8, c3: 0xFFFFFF, title: "ចំណងជើងមេរៀន ឬផ្នែកសំខាន់", body: "សេចក្តីពន្យល់សង្ខេបនៅខាងក្រោមនេះ" },
    { id: "btnShapeInfoCard", kind: "shape", cat: "callouts", layout: "callout", label: "Info Card (ខៀវ)", c1: 0xFCEFE6, c2: 0xC46218, c3: 0x8B3E08, title: "កំណត់សម្គាល់៖", body: "សរសេរខ្លឹមសារសំខាន់ៗនៅទីនេះ..." },
    { id: "btnShapeWarnCard", kind: "shape", cat: "callouts", layout: "callout", label: "Tip Card (មាស)", c1: 0xE6F7FF, c2: 0x0B86D9, c3: 0x07558C, title: "គន្លឹះ / ការព្រមាន៖", body: "សូមពិនិត្យចំណុចនេះឱ្យបានហ្មត់ចត់..." },
    { id: "btnShapeSuccessCard", kind: "shape", cat: "callouts", layout: "callout", label: "Summary Card (បៃតង)", c1: 0xEEF9EE, c2: 0x438D1F, c3: 0x26590D, title: "សង្ខេបលទ្ធផល៖", body: "ចំណុចសំខាន់ដែលសម្រេចបាន..." },
    { id: "btnShapeQuote", kind: "shape", cat: "cards", layout: "quote", label: "Quote Box", c1: 0xF5F5F5, c2: 0x555555, c3: 0x333333, title: "“សរសេរសម្រង់សម្តី ឬនិយមន័យសំខាន់ៗនៅទីនេះ...”", body: "— ប្រភព / អ្នកនិពន្ធ" },
    { id: "btnShapeBadge", kind: "shape", cat: "badges", layout: "badge", label: "Pill Badge", c1: 0x1862C4, c2: 0x1862C4, c3: 0xFFFFFF, title: "ចំណុចសំខាន់", body: "" },

    // === 50 NEW SHAPES & CALLOUTS ===
    { id: "sh_bannerGradient", kind: "shape", cat: "banners", layout: "banner", label: "១. Gradient Royal Banner", c1: 0x6E3B18, c2: 0x0E99E6, c3: 0xFFFFFF, title: "ចំណងជើងមេរៀនសំខាន់", body: "ខ្លឹមសារពន្យល់សង្ខេបនៅទីនេះ" },
    { id: "sh_bannerGold", kind: "shape", cat: "banners", layout: "banner", label: "២. Gold Ribbon Header", c1: 0x0B70A8, c2: 0x6E3B18, c3: 0xFFFFFF, title: "ចំណងជើងផ្នែកសំខាន់", body: "សេចក្តីពន្យល់បន្ថែម..." },
    { id: "sh_bannerAngled", kind: "shape", cat: "banners", layout: "chevron", label: "៣. Angled Banner", c1: 0x8B4A1B, c2: 0x0E99E6, c3: 0xFFFFFF, title: "ផ្នែកទី ១៖ គោលបំណង", body: "ការរៀបចំផែនការយុទ្ធសាស្ត្រ" },
    { id: "sh_bannerUnderline", kind: "shape", cat: "banners", layout: "underline", label: "៤. Underline Header", c1: 0xFFFFFF, c2: 0xD46C1E, c3: 0x8B4A1B, title: "ប្រធានបទសិក្សាសំខាន់", body: "សង្ខេបខ្លឹមសារមេរៀន" },
    { id: "sh_bannerChapter", kind: "shape", cat: "banners", layout: "banner", label: "៥. Chapter Cover Strip", c1: 0x4A2610, c2: 0xD46C1E, c3: 0xFFFFFF, title: "ជំពូកទី ១៖ សេចក្តីផ្តើម", body: "សាវតារ និងគោលបំណង" },
    { id: "sh_bannerSplit", kind: "shape", cat: "banners", layout: "split", label: "៦. Two-Tone Split Banner", c1: 0x8B4A1B, c2: 0x438D1F, c3: 0xFFFFFF, title: "ផ្នែកកិច្ចការ", body: "ព័ត៌មានលម្អិតសម្រាប់ក្រុមការងារ" },
    { id: "sh_bannerCorner", kind: "shape", cat: "banners", layout: "callout", label: "៧. Corner Accent Box", c1: 0xF8F4F0, c2: 0xD46C1E, c3: 0x8B4A1B, title: "ចំណុចផ្តោតសំខាន់", body: "សរសេរអត្ថបទពន្យល់នៅក្នុងប្រអប់នេះ..." },
    { id: "sh_bannerDarkExec", kind: "shape", cat: "banners", layout: "banner", label: "៨. Dark Executive Banner", c1: 0x2A231E, c2: 0x0E99E6, c3: 0xFFFFFF, title: "សេចក្តីសម្រេចគណៈគ្រប់គ្រង", body: "របាយការណ៍ប្រចាំឆ្នាំ ២០២៦" },
    { id: "sh_bannerEmerald", kind: "shape", cat: "banners", layout: "banner", label: "៩. Emerald Academic", c1: 0x3D6E18, c2: 0x8CE06C, c3: 0xFFFFFF, title: "កម្មវិធីសិក្សា និងបណ្តុះបណ្តាល", body: "វិធីសាស្ត្របង្រៀនទំនើប" },
    { id: "sh_bannerCrimson", kind: "shape", cat: "banners", layout: "banner", label: "១០. Crimson Alert", c1: 0x20209E, c2: 0x0E99E6, c3: 0xFFFFFF, title: "សេចក្តីជូនដំណឹងបន្ទាន់", body: "សូមអានសេចក្តីណែនាំខាងក្រោម" },

    { id: "sh_cardDef", kind: "shape", cat: "callouts", layout: "callout", label: "១១. ប្រអប់និយមន័យ (ស្វាយ)", c1: 0xFAF0F8, c2: 0x993299, c3: 0x661866, title: "និយមន័យ (Definition)៖", body: "សរសេរនិយមន័យ ឬអត្ថន័យបច្ចេកទេស..." },
    { id: "sh_cardDanger", kind: "shape", cat: "callouts", layout: "callout", label: "១២. ប្រអប់ហាមឃាត់ (ក្រហម)", c1: 0xF0F0FC, c2: 0x2B2BD1, c3: 0x1A1A9E, title: "សូមប្រុងប្រយ័ត្ន (Warning)៖", body: "ចំណុចដែលមិនគួរធ្វើ ឬត្រូវជៀសវាង..." },
    { id: "sh_cardRule", kind: "shape", cat: "callouts", layout: "callout", label: "១៣. ប្រអប់វិធានការ (ទឹកក្រូច)", c1: 0xECF5FC, c2: 0x146AD4, c3: 0x0E468B, title: "វិធានការ / គោលការណ៍៖", body: "សូមអនុវត្តតាមលក្ខខណ្ឌខាងក្រោម..." },
    { id: "sh_cardFormula", kind: "shape", cat: "callouts", layout: "callout", label: "១៤. ប្រអប់រូបមន្ត (Indigo)", c1: 0xFAF2ED, c2: 0xB84A24, c3: 0x7A2C12, title: "រូបមន្តសំខាន់ (Formula)៖", body: "y = mx + c   |   E = mc²   |   a² + b² = c²" },
    { id: "sh_cardExample", kind: "shape", cat: "callouts", layout: "callout", label: "១៥. ប្រអប់ឧទាហរណ៍ (Teal)", c1: 0xF6F6E8, c2: 0x8A880E, c3: 0x555406, title: "ឧទាហរណ៍ជាក់ស្តែង (Example)៖", body: "ឧទាហរណ៍ទី ១៖ ការគណនា និងការអនុវត្ត..." },
    { id: "sh_cardExercise", kind: "shape", cat: "callouts", layout: "callout", label: "១៦. ប្រអប់លំហាត់ (Cyan)", c1: 0xFAF4E6, c2: 0xC8960E, c3: 0x886204, title: "លំហាត់អនុវត្ត (Exercise)៖", body: "១. ចូរដោះស្រាយលំហាត់ខាងក្រោមនេះ..." },
    { id: "sh_cardChecklist", kind: "shape", cat: "callouts", layout: "callout", label: "១៧. ប្រអប់ Checklist", c1: 0xEEF9EE, c2: 0x438D1F, c3: 0x26590D, title: "បញ្ជីត្រួតពិនិត្យ (Checklist)៖", body: "☑ ជំហានទី ១ រួចរាល់   ☑ ជំហានទី ២ រួចរាល់" },
    { id: "sh_cardTakeaway", kind: "shape", cat: "callouts", layout: "callout", label: "១៨. ប្រអប់ Key Takeaway", c1: 0xF5EFEA, c2: 0x8B4A1B, c3: 0x5E2E0F, title: "ចំណុចស្នូល (Key Takeaway)៖", body: "ខ្លឹមសារសំខាន់បំផុតដែលត្រូវចងចាំ..." },
    { id: "sh_cardFaq", kind: "shape", cat: "callouts", layout: "callout", label: "១៩. ប្រអប់សំណួរ-ចម្លើយ", c1: 0xF7F3EE, c2: 0xD46C1E, c3: 0x8B4A1B, title: "សំណួរ (Q)៖ តើត្រូវធ្វើដូចម្តេច?", body: "ចម្លើយ (A)៖ សូមអនុវត្តតាមជំហានងាយៗ..." },
    { id: "sh_cardStep", kind: "shape", cat: "callouts", layout: "callout", label: "២០. ប្រអប់ជំហានណែនាំ", c1: 0xF0F7F4, c2: 0x438D1F, c3: 0x1E5E12, title: "ជំហានណែនាំ៖", body: "អនុវត្តតាមលំដាប់ពី ១ ដល់ ៣ ខាងក្រោម..." },
    { id: "sh_stickyYellow", kind: "shape", cat: "callouts", layout: "sticky", label: "២១. Sticky Note (លឿង)", c1: 0xC8F7FF, c2: 0x0E99E6, c3: 0x4A3A00, title: "កំណត់ចំណាំរហ័ស៖", body: "• ចំណុចត្រូវកែសម្រួល   • កាលបរិច្ឆេទបញ្ចប់" },
    { id: "sh_stickyMint", kind: "shape", cat: "callouts", layout: "sticky", label: "២២. Sticky Note (បៃតងខ្ចី)", c1: 0xE6FAD8, c2: 0x438D1F, c3: 0x1B4D10, title: "គំនិតថ្មី (Idea)៖", body: "• សាកល្បងវិធីសាស្ត្រថ្មី   • ពិភាក្សាក្រុម" },

    { id: "sh_bubbleLeft", kind: "shape", cat: "bubbles", layout: "bubbleLeft", label: "២៣. Speech Bubble ឆ្វេង", c1: 0xFCEFE6, c2: 0xC46218, c3: 0x8B4A1B, title: "សួស្តី!", body: "សរសេរមតិយោបល់ ឬការណែនាំនៅទីនេះ..." },
    { id: "sh_bubbleRight", kind: "shape", cat: "bubbles", layout: "bubbleRight", label: "២៤. Speech Bubble ស្តាំ", c1: 0xEEF9EE, c2: 0x438D1F, c3: 0x26590D, title: "ចំណាប់អារម្មណ៍៖", body: "នេះជាចម្លើយ ឬការឆ្លើយតប..." },
    { id: "sh_thoughtCloud", kind: "shape", cat: "bubbles", layout: "cloud", label: "២៥. Thought Cloud", c1: 0xFAF0F8, c2: 0x993299, c3: 0x661866, title: "គំនិតច្នៃប្រឌិត", body: "តើយើងអាចកែលម្អអ្វីបានខ្លះ?" },
    { id: "sh_calloutUp", kind: "shape", cat: "bubbles", layout: "calloutUp", label: "២៦. Callout ចង្អុលឡើង", c1: 0xE6F7FF, c2: 0x0B86D9, c3: 0x07558C, title: "ចំណុចខាងលើ៖", body: "ពន្យល់ពីទិន្នន័យ ឬរូបភាពខាងលើ" },
    { id: "sh_calloutDown", kind: "shape", cat: "bubbles", layout: "calloutDown", label: "២៧. Callout ចង្អុលក្រោម", c1: 0xFAF2ED, c2: 0xB84A24, c3: 0x7A2C12, title: "ចំណុចខាងក្រោម៖", body: "ពន្យល់ពីទិន្នន័យ ឬតារាងខាងក្រោម" },
    { id: "sh_tagRight", kind: "shape", cat: "bubbles", layout: "arrowTag", label: "២៨. Arrow Tag ស្តាំ", c1: 0x8B4A1B, c2: 0x0E99E6, c3: 0xFFFFFF, title: "ជំហានបន្ទាប់ ➜", body: "សូមពិនិត្យលទ្ធផលនៅផ្នែកបន្ទាប់" },
    { id: "sh_ribbonFold", kind: "shape", cat: "bubbles", layout: "folded", label: "២៩. Folded Corner", c1: 0xF5F5F5, c2: 0x8B4A1B, c3: 0x222222, title: "ឯកសារបន្ថែម", body: "សូមទុកឯកសារយោងនៅទីនេះ..." },
    { id: "sh_announce", kind: "shape", cat: "bubbles", layout: "callout", label: "៣០. ប្រអប់ប្រកាសព័ត៌មាន", c1: 0xE8F6FF, c2: 0x0E99E6, c3: 0x8B4A1B, title: "📢 សេចក្តីប្រកាស៖", body: "កាលវិភាគប្រជុំ និងការផ្លាស់ប្តូរថ្មី..." },
    { id: "sh_stepCallout1", kind: "shape", cat: "bubbles", layout: "numCard", label: "៣១. ប្រអប់លេខ 01", c1: 0xFCEFE6, c2: 0x8B4A1B, c3: 0x222222, title: "01 | ចំណុចទីមួយ", body: "ពិពណ៌នាខ្លឹមសារនៃចំណុចទី ១" },
    { id: "sh_stepCallout2", kind: "shape", cat: "bubbles", layout: "numCard", label: "៣២. ប្រអប់លេខ 02", c1: 0xEEF9EE, c2: 0x438D1F, c3: 0x222222, title: "02 | ចំណុចទីពីរ", body: "ពិពណ៌នាខ្លឹមសារនៃចំណុចទី ២" },

    { id: "sh_quoteClassic", kind: "shape", cat: "cards", layout: "quote", label: "៣៣. Classic Quote", c1: 0xF7F3EE, c2: 0x8B4A1B, c3: 0x333333, title: "“ការអប់រំគឺជាអាវុធដ៏មានឥទ្ធិពលបំផុត...”", body: "— Nelson Mandela" },
    { id: "sh_quoteGold", kind: "shape", cat: "cards", layout: "quote", label: "៣៤. Gold Quote Box", c1: 0xE8F6FF, c2: 0x0E99E6, c3: 0x5E2E0F, title: "“ចំណេះដឹងគឺជាទ្រព្យសម្បត្តិមិនចេះរីងស្ងួត”", body: "— សុភាសិត" },
    { id: "sh_testimonial", kind: "shape", cat: "cards", layout: "card", label: "៣៥. Testimonial Card", c1: 0xFFFFFF, c2: 0xD46C1E, c3: 0x222222, title: "★★★★★ វាយតម្លៃល្អឥតខ្ចោះ", body: "“កម្មវិធីនេះជួយសន្សំពេលវេលាបានច្រើន!”" },
    { id: "sh_statBig", kind: "shape", cat: "cards", layout: "stat", label: "៣៦. Stat Metric 98.5%", c1: 0x8B4A1B, c2: 0x0E99E6, c3: 0xFFFFFF, title: "98.5%", body: "អត្រាជោគជ័យនៃការអនុវត្តគម្រោង" },
    { id: "sh_kpiUp", kind: "shape", cat: "cards", layout: "stat", label: "៣៧. KPI ▲ +24.8%", c1: 0xEEF9EE, c2: 0x438D1F, c3: 0x26590D, title: "▲ +24.8%", body: "កំណើនប្រសិទ្ធភាពធៀបនឹងឆ្នាំមុន" },
    { id: "sh_feature2", kind: "shape", cat: "cards", layout: "card", label: "៣៨. Feature Card", c1: 0xF8F9FA, c2: 0x8B4A1B, c3: 0x222222, title: "លក្ខណៈពិសេសសំខាន់", body: "✓ លឿនទាន់ចិត្ត   ✓ ស្រួលប្រើប្រាស់   ✓ ស្តង់ដារ" },
    { id: "sh_profileCard", kind: "shape", cat: "cards", layout: "card", label: "៣៩. Profile Card", c1: 0xF5F7FA, c2: 0xD46C1E, c3: 0x8B4A1B, title: "👤 លោក/លោកស្រី [ឈ្មោះវាគ្មិន]", body: "តួនាទី៖ នាយកគម្រោង | បទពិសោធន៍ ១០ ឆ្នាំ" },
    { id: "sh_certFrame", kind: "shape", cat: "cards", layout: "frame", label: "៤០. Certificate Frame", c1: 0xFAF6EE, c2: 0x0E99E6, c3: 0x8B4A1B, title: "លិខិតសរសើរ / ស្នាដៃឆ្នើម", body: "ប្រគល់ជូនសម្រាប់កិច្ចខិតខំប្រឹងប្រែងដ៏ល្អ" },
    { id: "sh_dashedBox", kind: "shape", cat: "cards", layout: "dashed", label: "៤១. Dashed Cutout Box", c1: 0xFAFAFA, c2: 0x8B4A1B, c3: 0x333333, title: "តំបន់កំណត់សម្គាល់ពិសេស", body: "អាចកាត់ ឬបំពេញព័ត៌មានបន្ថែមនៅទីនេះ..." },
    { id: "sh_glassCard", kind: "shape", cat: "cards", layout: "card", label: "៤២. Glass Light Card", c1: 0xFCFAF8, c2: 0xC46218, c3: 0x222222, title: "កាតព័ត៌មានទំនើប", body: "រចនាបទស្រាលស្អាត សមសម្រាប់បទបង្ហាញ" },

    { id: "sh_sealGold", kind: "shape", cat: "badges", layout: "badge", label: "៤៣. Gold Seal", c1: 0x0E99E6, c2: 0x8B4A1B, c3: 0x5E2E0F, title: "★ គុណភាពខ្ពស់", body: "" },
    { id: "sh_starburst", kind: "shape", cat: "badges", layout: "star", label: "៤៤. Starburst ថ្មី!", c1: 0x2B2BD1, c2: 0x0E99E6, c3: 0xFFFFFF, title: "ថ្មី!", body: "" },
    { id: "sh_pillApproved", kind: "shape", cat: "badges", layout: "badge", label: "៤៥. ✓ អនុម័ត", c1: 0x438D1F, c2: 0x438D1F, c3: 0xFFFFFF, title: "✓ អនុម័ត", body: "" },
    { id: "sh_pillPending", kind: "shape", cat: "badges", layout: "badge", label: "៤៦. ⏳ រង់ចាំ", c1: 0x0E99E6, c2: 0x0E99E6, c3: 0xFFFFFF, title: "⏳ រង់ចាំ", body: "" },
    { id: "sh_pillUrgent", kind: "shape", cat: "badges", layout: "badge", label: "៤៧. ! បន្ទាន់", c1: 0x2B2BD1, c2: 0x2B2BD1, c3: 0xFFFFFF, title: "! បន្ទាន់", body: "" },
    { id: "sh_bookmarkTab", kind: "shape", cat: "badges", layout: "badge", label: "៤៨. Bookmark Tab", c1: 0x8B4A1B, c2: 0x0E99E6, c3: 0xFFFFFF, title: "ផ្នែកសំខាន់", body: "" },
    { id: "sh_hexBadge", kind: "shape", cat: "badges", layout: "hex", label: "៤៩. Hexagon VIP", c1: 0xB83E74, c2: 0xFFFFFF, c3: 0xFFFFFF, title: "VIP", body: "" },
    { id: "sh_shieldBox", kind: "shape", cat: "badges", layout: "callout", label: "៥០. Shield Safe Box", c1: 0xEEF6FC, c2: 0x8B4A1B, c3: 0x8B4A1B, title: "🛡 សុវត្ថិភាព និងទំនុកចិត្ត", body: "ទិន្នន័យត្រូវបានការពារតាមស្តង់ដារ" },

    // === EXISTING 8 ICONS ===
    { id: "btnIconCheck", kind: "icon", cat: "status", label: "✓", glyph: "✓", c1: 0x458E22 },
    { id: "btnIconStar", kind: "icon", cat: "status", label: "★", glyph: "★", c1: 0x0E99E6 },
    { id: "btnIconInfo", kind: "icon", cat: "status", label: "i", glyph: "i", c1: 0xC46218 },
    { id: "btnIconWarn", kind: "icon", cat: "status", label: "!", glyph: "!", c1: 0x1D5FD9 },
    { id: "btnIconArrow", kind: "icon", cat: "status", label: "➜", glyph: "➜", c1: 0x7A7300 },
    { id: "btnIconIdea", kind: "icon", cat: "status", label: "✦", glyph: "✦", c1: 0xA83E72 },
    { id: "btnIconTarget", kind: "icon", cat: "status", label: "◎", glyph: "◎", c1: 0x2B2BD1 },
    { id: "btnIconDiamond", kind: "icon", cat: "status", label: "◆", glyph: "◆", c1: 0x6E3B18 },

    // === 40 NEW ICONS ===
    { id: "ic_cross", kind: "icon", cat: "status", label: "✕ ខុស", glyph: "✕", c1: 0x2B2BD1 },
    { id: "ic_question", kind: "icon", cat: "status", label: "? សួរ", glyph: "?", c1: 0xD46C1E },
    { id: "ic_plus", kind: "icon", cat: "status", label: "+ បន្ថែម", glyph: "+", c1: 0x438D1F },
    { id: "ic_lock", kind: "icon", cat: "status", label: "⚿ សោ", glyph: "⚿", c1: 0x555555 },
    { id: "ic_unlock", kind: "icon", cat: "status", label: "✔ បើក", glyph: "✔", c1: 0x438D1F },
    { id: "ic_refresh", kind: "icon", cat: "status", label: "↻ កែថ្មី", glyph: "↻", c1: 0x0E99E6 },
    { id: "ic_download", kind: "icon", cat: "status", label: "⬇ ទាញ", glyph: "⬇", c1: 0x8B4A1B },
    { id: "ic_upload", kind: "icon", cat: "status", label: "⬆ ឡើង", glyph: "⬆", c1: 0xB83E74 },
    { id: "ic_briefcase", kind: "icon", cat: "business", label: "⚒ ការងារ", glyph: "⚒", c1: 0x8B4A1B },
    { id: "ic_calendar", kind: "icon", cat: "business", label: "▦ ថ្ងៃ", glyph: "▦", c1: 0xD46C1E },
    { id: "ic_clock", kind: "icon", cat: "business", label: "⏱ ម៉ោង", glyph: "⏱", c1: 0x0E99E6 },
    { id: "ic_chartUp", kind: "icon", cat: "business", label: "↗ កើន", glyph: "↗", c1: 0x438D1F },
    { id: "ic_money", kind: "icon", cat: "business", label: "$ ប្រាក់", glyph: "$", c1: 0x3D6E18 },
    { id: "ic_trophy", kind: "icon", cat: "business", label: "♛ ពាន", glyph: "♛", c1: 0x0B86D9 },
    { id: "ic_flag", kind: "icon", cat: "business", label: "⚑ ទង់", glyph: "⚑", c1: 0x2B2BD1 },
    { id: "ic_pin", kind: "icon", cat: "business", label: "⌖ ទីតាំង", glyph: "⌖", c1: 0xB83E74 },
    { id: "ic_book", kind: "icon", cat: "edu", label: "▤ សៀវភៅ", glyph: "▤", c1: 0x8B4A1B },
    { id: "ic_grad", kind: "icon", cat: "edu", label: "✪ សិក្សា", glyph: "✪", c1: 0x5E2E0F },
    { id: "ic_pen", kind: "icon", cat: "edu", label: "✎ កែ", glyph: "✎", c1: 0xD46C1E },
    { id: "ic_search", kind: "icon", cat: "edu", label: "⌕ រក", glyph: "⌕", c1: 0x8A880E },
    { id: "ic_atom", kind: "icon", cat: "edu", label: "⚛ វិទ្យា", glyph: "⚛", c1: 0xB83E74 },
    { id: "ic_scale", kind: "icon", cat: "edu", label: "⚖ ស្មើ", glyph: "⚖", c1: 0x438D1F },
    { id: "ic_list", kind: "icon", cat: "edu", label: "☰ បញ្ជី", glyph: "☰", c1: 0x555555 },
    { id: "ic_doc", kind: "icon", cat: "edu", label: "❑ ឯកសារ", glyph: "❑", c1: 0x0E99E6 },
    { id: "ic_user", kind: "icon", cat: "comm", label: "☻ មនុស្ស", glyph: "☻", c1: 0x8B4A1B },
    { id: "ic_team", kind: "icon", cat: "comm", label: "❖ ក្រុម", glyph: "❖", c1: 0xD46C1E },
    { id: "ic_mail", kind: "icon", cat: "comm", label: "✉ សារ", glyph: "✉", c1: 0x0E99E6 },
    { id: "ic_phone", kind: "icon", cat: "comm", label: "☎ ទូរស័ព្ទ", glyph: "☎", c1: 0x438D1F },
    { id: "ic_chat", kind: "icon", cat: "comm", label: "❝ មតិ", glyph: "❝", c1: 0xB83E74 },
    { id: "ic_bell", kind: "icon", cat: "comm", label: "♫ ដំណឹង", glyph: "♫", c1: 0x146AD4 },
    { id: "ic_announce", kind: "icon", cat: "comm", label: "▶ ប្រកាស", glyph: "▶", c1: 0x2B2BD1 },
    { id: "ic_link", kind: "icon", cat: "comm", label: "∞ តភ្ជាប់", glyph: "∞", c1: 0x8A880E },
    { id: "ic_gear", kind: "icon", cat: "tech", label: "⚙ ការកំណត់", glyph: "⚙", c1: 0x555555 },
    { id: "ic_bolt", kind: "icon", cat: "tech", label: "⚡ លឿន", glyph: "⚡", c1: 0x0E99E6 },
    { id: "ic_globe", kind: "icon", cat: "tech", label: "⊕ សកល", glyph: "⊕", c1: 0xD46C1E },
    { id: "ic_cloud", kind: "icon", cat: "tech", label: "☁ ពពក", glyph: "☁", c1: 0xC46218 },
    { id: "ic_shield", kind: "icon", cat: "tech", label: "◈ ការពារ", glyph: "◈", c1: 0x438D1F },
    { id: "ic_heart", kind: "icon", cat: "tech", label: "♥ ស្រឡាញ់", glyph: "♥", c1: 0x2B2BD1 },
    { id: "ic_sun", kind: "icon", cat: "tech", label: "☀ ភ្លឺ", glyph: "☀", c1: 0x146AD4 },
    { id: "ic_flower", kind: "icon", cat: "tech", label: "✿ ផ្កា", glyph: "✿", c1: 0xB83E74 },

    // === EXISTING 5 WORDARTS (NOW EDITABLE!) ===
    { id: "btnWaRoyal", kind: "wordart", cat: "royal", label: "Royal Navy & Gold", title: "ចំណងជើងសំខាន់", c1: 0x6E3B18, c2: 0x1E9EE8, outline: true, glow: false, warp: 0 },
    { id: "btnWaOcean", kind: "wordart", cat: "gradient", label: "Ocean Blue", title: "ចំណងជើងទំនើប", c1: 0xB86214, c2: 0xF0D2A8, outline: true, glow: false, warp: 0 },
    { id: "btnWaEmerald", kind: "wordart", cat: "gradient", label: "Emerald Green", title: "ការអភិវឌ្ឍប្រកបដោយចីរភាព", c1: 0x4A7E18, c2: 0xBEE39E, outline: true, glow: false, warp: 0 },
    { id: "btnWaCrimson", kind: "wordart", cat: "royal", label: "Crimson Gold", title: "របាយការណ៍សង្ខេប", c1: 0x2626B8, c2: 0x3CB8F5, outline: true, glow: false, warp: 0 },
    { id: "btnWaArch", kind: "wordart", cat: "curved", label: "អក្សរកោង (Arched Curve)", title: "ព្រះរាជាណាចក្រកម្ពុជា", c1: 0x6E3B18, c2: 0x1E9EE8, outline: true, glow: false, warp: 9 },

    // === 30 NEW EDITABLE WORDARTS ===
    { id: "wa_khmerImperial", kind: "wordart", cat: "royal", label: "១. Imperial Gold", title: "ចំណងជើងអធិរាជមាស", c1: 0x0B86D9, c2: 0x5E2E0F, outline: true, glow: true, warp: 0 },
    { id: "wa_navySilver", kind: "wordart", cat: "royal", label: "២. Navy & Silver", title: "ចំណងជើងទំនើប", c1: 0x8B4A1B, c2: 0xD0D0D0, outline: true, glow: false, warp: 0 },
    { id: "wa_burgundy", kind: "wordart", cat: "royal", label: "៣. Burgundy Bronze", title: "ឯកសារស្រាវជ្រាវ", c1: 0x201880, c2: 0x8AC4E8, outline: true, glow: false, warp: 0 },
    { id: "wa_templeGold", kind: "wordart", cat: "royal", label: "៤. Temple Gold", title: "អរិយធម៌ខ្មែរ", c1: 0x0A78B8, c2: 0x3A2008, outline: true, glow: true, warp: 0 },
    { id: "wa_charcoal", kind: "wordart", cat: "royal", label: "៥. Academic Dark", title: "របាយការណ៍ប្រចាំឆ្នាំ", c1: 0x333333, c2: 0x0E99E6, outline: true, glow: false, warp: 0 },
    { id: "wa_sapphire", kind: "wordart", cat: "royal", label: "៦. Midnight Sapphire", title: "គម្រោងអភិវឌ្ឍន៍", c1: 0x6E3B18, c2: 0xFFFFFF, outline: true, glow: true, warp: 0 },
    { id: "wa_sunsetCoral", kind: "wordart", cat: "gradient", label: "៧. Sunset Gold", title: "ទស្សនវិស័យថ្មី", c1: 0x2068E8, c2: 0x0EA5F0, outline: true, glow: false, warp: 0 },
    { id: "wa_auroraTeal", kind: "wordart", cat: "gradient", label: "៨. Aurora Teal-Purple", title: "នវានុវត្តន៍បច្ចេកវិទ្យា", c1: 0x8A880E, c2: 0xB83E74, outline: true, glow: true, warp: 0 },
    { id: "wa_turquoise", kind: "wordart", cat: "gradient", label: "៩. Ocean Turquoise", title: "បរិស្ថានបៃតង", c1: 0xA89C00, c2: 0x5E2E0F, outline: true, glow: false, warp: 0 },
    { id: "wa_forestLime", kind: "wordart", cat: "gradient", label: "១០. Forest Emerald", title: "កសិកម្មទំនើប", c1: 0x438D1F, c2: 0xD46C1E, outline: true, glow: false, warp: 0 },
    { id: "wa_magenta", kind: "wordart", cat: "gradient", label: "១១. Magenta Rose", title: "សិល្បៈ និងការរចនា", c1: 0x7A24B8, c2: 0xD8A8F5, outline: true, glow: true, warp: 0 },
    { id: "wa_electricBlue", kind: "wordart", cat: "gradient", label: "១២. Electric Cyan", title: "យុគសម័យឌីជីថល", c1: 0xE89610, c2: 0x763E18, outline: true, glow: true, warp: 0 },
    { id: "wa_solarAmber", kind: "wordart", cat: "gradient", label: "១៣. Solar Amber", title: "ថាមពលវិជ្ជមាន", c1: 0x087AE8, c2: 0x203596, outline: true, glow: false, warp: 0 },
    { id: "wa_berryViolet", kind: "wordart", cat: "gradient", label: "១៤. Berry Violet", title: "យុទ្ធសាស្ត្រទីផ្សារ", c1: 0xA83E72, c2: 0xE8B4D0, outline: true, glow: true, warp: 0 },
    { id: "wa_neonBlue", kind: "wordart", cat: "neon", label: "១៥. Neon Cyber Blue", title: "បច្ចេកវិទ្យា AI", c1: 0xFFFFFF, c2: 0xE89610, outline: true, glow: true, warp: 0 },
    { id: "wa_neonGreen", kind: "wordart", cat: "neon", label: "១៦. Neon Emerald", title: "ជោគជ័យថ្មី", c1: 0xFFFFFF, c2: 0x438D1F, outline: true, glow: true, warp: 0 },
    { id: "wa_neonPink", kind: "wordart", cat: "neon", label: "១៧. Neon Rose", title: "ច្នៃប្រឌិតគ្មានដែនកំណត់", c1: 0xFFFFFF, c2: 0xB83E74, outline: true, glow: true, warp: 0 },
    { id: "wa_neonGold", kind: "wordart", cat: "neon", label: "១៨. Neon Gold Halo", title: "កំពូលស្នាដៃ", c1: 0x5E2E0F, c2: 0x0EB8FF, outline: true, glow: true, warp: 0 },
    { id: "wa_soft3D", kind: "wordart", cat: "neon", label: "១៩. Soft 3D Shadow", title: "សារសំខាន់", c1: 0x8B4A1B, c2: 0x999999, outline: false, glow: false, warp: 0 },
    { id: "wa_darkPill", kind: "wordart", cat: "neon", label: "២០. White on Navy Pill", title: "ប្រធានបទពិសេស", c1: 0xFFFFFF, c2: 0x8B4A1B, outline: true, glow: true, warp: 0 },
    { id: "wa_chrome", kind: "wordart", cat: "metallic", label: "២១. Chrome Silver", title: "ស្តង់ដារអន្តរជាតិ", c1: 0x707070, c2: 0xE8E8E8, outline: true, glow: true, warp: 0 },
    { id: "wa_roseGold", kind: "wordart", cat: "metallic", label: "២២. Rose Gold", title: "ការរចនាប្រណីត", c1: 0x6A6AE0, c2: 0xB8C8F5, outline: true, glow: false, warp: 0 },
    { id: "wa_doubleNavy", kind: "wordart", cat: "metallic", label: "២៣. Double Outline Navy", title: "ផ្នែកទី ១", c1: 0xFFFFFF, c2: 0x8B4A1B, outline: true, glow: false, warp: 0 },
    { id: "wa_whiteGold", kind: "wordart", cat: "metallic", label: "២៤. White + Gold", title: "សូមស្វាគមន៍", c1: 0xFFFFFF, c2: 0x0E99E6, outline: true, glow: true, warp: 0 },
    { id: "wa_steel", kind: "wordart", cat: "metallic", label: "២៥. Brushed Steel", title: "វិស្វកម្មសំណង់", c1: 0x685545, c2: 0xB0C0D0, outline: true, glow: false, warp: 0 },
    { id: "wa_archDown", kind: "wordart", cat: "curved", label: "២៦. អក្សរកោងចុះក្រោម", title: "មាតិកាមេរៀន", c1: 0x8B4A1B, c2: 0x0E99E6, outline: false, glow: false, warp: 10 },
    { id: "wa_wave", kind: "wordart", cat: "curved", label: "២៧. អក្សររលកទឹក", title: "ដំណើរកម្សាន្ត", c1: 0xD46C1E, c2: 0x8B4A1B, outline: false, glow: true, warp: 21 },
    { id: "wa_slant", kind: "wordart", cat: "curved", label: "២៨. បដាបៃតងអក្សរស", title: "សកម្មភាពសំខាន់ៗ", c1: 0xFFFFFF, c2: 0x438D1F, outline: true, glow: true, warp: 0 },
    { id: "wa_framedTitle", kind: "wordart", cat: "curved", label: "២៩. ចំណងជើងមានស៊ុម", title: "សេចក្តីផ្តើម", c1: 0x8B4A1B, c2: 0x0E99E6, outline: true, glow: false, warp: 0 },
    { id: "wa_khmerDouble", kind: "wordart", cat: "curved", label: "៣០. ក្បាច់ចំណងជើងខ្មែរ", title: "ព្រះរាជាណាចក្រកម្ពុជា", c1: 0x0B70A8, c2: 0x5E2E0F, outline: true, glow: true, warp: 0 }
  ];

  const BY_ID = {};
  ITEMS.forEach(it => { BY_ID[it.id] = it; });

  function renderChartPngBase64(spec, customData) {
    const W = 1200, H = 720;
    const canvas = document.createElement("canvas");
    canvas.width = W; canvas.height = H;
    const ctx = canvas.getContext("2d");

    ctx.fillStyle = "#FFFFFF";
    ctx.fillRect(0, 0, W, H);
    ctx.strokeStyle = "#E2E8F0";
    ctx.lineWidth = 3;
    ctx.strokeRect(10, 10, W - 20, H - 20);

    const c1 = bgrToCss(spec.c1), c2 = bgrToCss(spec.c2), c3 = bgrToCss(spec.c3);
    const pal = [c1, c2, c3, "#0E888A", "#743EB8", "#DA9414"];

    const chartTitle = (customData && customData.title) || spec.title || "របាយការណ៍ទិន្នន័យ";
    ctx.fillStyle = c1;
    ctx.font = 'bold 34px "Khmer OS Siemreap", -apple-system, sans-serif';
    ctx.textAlign = "center";
    ctx.fillText(chartTitle, W / 2, 68);

    const ct = spec.ctype || "col";
    const cats = (customData && customData.categories && customData.categories.length)
      ? customData.categories
      : ["ត្រីមាស ១", "ត្រីមាស ២", "ត្រីមាស ៣", "ត្រីមាស ៤"];
    const d1 = (customData && customData.series && customData.series[0] && customData.series[0].values.length)
      ? customData.series[0].values
      : [65, 82, 74, 95];
    const d2 = (customData && customData.series && customData.series[1] && customData.series[1].values.length)
      ? customData.series[1].values
      : [48, 60, 88, 72];
    const maxVal = Math.max(100, ...d1.map(Number), ...d2.map(Number), 1);
    const px = 120, py = 120, pw = 980, ph = 490;

    if (ct === "pie" || ct === "pieExploded" || ct === "donut" || ct === "donutThin" || ct === "gauge") {
      const vals = (customData && customData.series && customData.series[0])
        ? customData.series[0].values.map(v => Math.max(0.01, Number(v) || 0))
        : (ct === "gauge" ? [82, 18] : [35, 28, 22, 15]);
      const total = vals.reduce((a, b) => a + b, 0) || 1;
      const lbls = cats.map((c, idx) => {
        const v = vals[idx] !== undefined ? vals[idx] : 0;
        const pct = Math.round((v / total) * 100);
        return c + " (" + v + " / " + pct + "%)";
      });
      const cx = W * 0.40, cy = H * 0.54, rad = 210;
      let start = ct === "gauge" ? Math.PI : -Math.PI / 2;
      const spanTotal = ct === "gauge" ? Math.PI : Math.PI * 2;
      vals.forEach((v, idx) => {
        const ang = (v / total) * spanTotal;
        const off = (ct === "pieExploded" && idx === 0) ? 18 : 0;
        const mid = start + ang / 2;
        ctx.beginPath();
        ctx.moveTo(cx + Math.cos(mid) * off, cy + Math.sin(mid) * off);
        ctx.arc(cx + Math.cos(mid) * off, cy + Math.sin(mid) * off, rad, start, start + ang);
        ctx.closePath();
        ctx.fillStyle = ct === "gauge" && idx === 1 ? "#E2E8F0" : pal[idx % pal.length];
        ctx.fill();
        start += ang;
      });
      if (ct === "donut" || ct === "donutThin" || ct === "gauge") {
        ctx.beginPath();
        ctx.arc(cx, cy, ct === "donutThin" ? 150 : 115, 0, Math.PI * 2);
        ctx.fillStyle = "#FFFFFF";
        ctx.fill();
        ctx.fillStyle = c1;
        ctx.font = 'bold 44px "Segoe UI", sans-serif';
        const gPct = Math.round((vals[0] / total) * 100) + "%";
        ctx.fillText(ct === "gauge" ? gPct : String(Math.round(total)), cx, cy + 16);
      }
      lbls.slice(0, 8).forEach((lb, idx) => {
        ctx.fillStyle = ct === "gauge" && idx === 1 ? "#CBD5E1" : pal[idx % pal.length];
        ctx.fillRect(W * 0.68, 190 + idx * 50, 22, 22);
        ctx.fillStyle = "#1E293B";
        ctx.font = '20px "Khmer OS Siemreap", -apple-system, sans-serif';
        ctx.textAlign = "left";
        ctx.fillText(lb, W * 0.68 + 32, 209 + idx * 50);
      });
    } else if (ct === "radar" || ct === "radarFilled") {
      const cx = W / 2, cy = H * 0.55, rad = 210, n = Math.max(3, Math.min(8, cats.length));
      for (let r = 1; r <= 4; r++) {
        ctx.beginPath();
        for (let i = 0; i < n; i++) {
          const a = (2 * Math.PI * i / n) - Math.PI / 2;
          const rr = rad * (r / 4);
          if (i === 0) ctx.moveTo(cx + Math.cos(a) * rr, cy + Math.sin(a) * rr);
          else ctx.lineTo(cx + Math.cos(a) * rr, cy + Math.sin(a) * rr);
        }
        ctx.closePath();
        ctx.strokeStyle = "#CBD5E1"; ctx.lineWidth = 2; ctx.stroke();
      }
      const scores = Array.from({ length: n }, (_, i) => Math.max(0.1, Math.min(1, (Number(d1[i]) || 60) / maxVal)));
      ctx.beginPath();
      scores.forEach((sc, i) => {
        const a = (2 * Math.PI * i / n) - Math.PI / 2;
        if (i === 0) ctx.moveTo(cx + Math.cos(a) * rad * sc, cy + Math.sin(a) * rad * sc);
        else ctx.lineTo(cx + Math.cos(a) * rad * sc, cy + Math.sin(a) * rad * sc);
      });
      ctx.closePath();
      ctx.fillStyle = c1 + (ct === "radarFilled" ? "77" : "33");
      ctx.fill();
      ctx.strokeStyle = c1; ctx.lineWidth = 4; ctx.stroke();
    } else if (ct === "bar" || ct === "barStacked" || ct === "barPct100" || ct === "progress" || ct === "funnel" || ct === "bullet" || ct === "diverge") {
      const vals = cats.map((_, i) => Number(d1[i] !== undefined ? d1[i] : 60));
      const rowStep = Math.min(115, Math.floor(ph / Math.max(1, vals.length)));
      vals.forEach((v, i) => {
        const y = py + 24 + i * rowStep;
        ctx.fillStyle = "#334155";
        ctx.font = '20px "Khmer OS Siemreap", sans-serif';
        ctx.textAlign = "left";
        ctx.fillText(cats[i] || ("Item " + (i + 1)), 38, y + 34);
        if (ct === "funnel") {
          const w = Math.max(40, (Math.abs(v) / maxVal) * pw);
          ctx.fillStyle = pal[i % pal.length];
          ctx.fillRect(px + (pw - w) / 2, y, w, Math.min(60, rowStep - 16));
        } else if (ct === "diverge") {
          const mid = px + pw * 0.45;
          const bw = (Math.abs(v) / maxVal) * (pw * 0.45);
          ctx.fillStyle = v >= 0 ? c1 : c2;
          ctx.fillRect(v >= 0 ? mid : mid - bw, y + 6, bw, Math.min(48, rowStep - 18));
        } else {
          ctx.fillStyle = "#F1F5F9";
          ctx.fillRect(px + 100, y + 6, pw - 160, Math.min(48, rowStep - 18));
          const barW = Math.max(6, (Math.max(0, v) / maxVal) * (pw - 160));
          ctx.fillStyle = pal[i % pal.length];
          ctx.fillRect(px + 100, y + 6, barW, Math.min(48, rowStep - 18));
          ctx.fillStyle = "#0F172A";
          ctx.font = 'bold 20px "Segoe UI", sans-serif';
          ctx.fillText(String(v), px + 100 + barW + 12, y + 38);
        }
      });
    } else if (ct === "line" || ct === "lineSmooth" || ct === "lineMarkers" || ct === "lineMulti" || ct === "area" || ct === "areaStacked" || ct === "lineForecast" || ct === "scatter") {
      for (let g = 0; g <= 4; g++) {
        const gy = py + (ph * g / 4);
        ctx.strokeStyle = "#E2E8F0"; ctx.lineWidth = 2;
        ctx.beginPath(); ctx.moveTo(px, gy); ctx.lineTo(px + pw, gy); ctx.stroke();
      }
      const nPts = Math.max(2, cats.length);
      const drawSeries = (arr, col, isArea) => {
        ctx.beginPath();
        for (let i = 0; i < nPts; i++) {
          const v = Number(arr[i] !== undefined ? arr[i] : 50);
          const x = px + (i * (pw / (nPts - 1)));
          const y = py + ph - (Math.max(0, v) / maxVal) * ph;
          if (i === 0) ctx.moveTo(x, y); else ctx.lineTo(x, y);
        }
        if (isArea) {
          ctx.lineTo(px + pw, py + ph); ctx.lineTo(px, py + ph); ctx.closePath();
          ctx.fillStyle = col + "44"; ctx.fill();
          ctx.beginPath();
          for (let i = 0; i < nPts; i++) {
            const v = Number(arr[i] !== undefined ? arr[i] : 50);
            const x = px + (i * (pw / (nPts - 1)));
            const y = py + ph - (Math.max(0, v) / maxVal) * ph;
            if (i === 0) ctx.moveTo(x, y); else ctx.lineTo(x, y);
          }
        }
        ctx.strokeStyle = col; ctx.lineWidth = 5; ctx.stroke();
        for (let i = 0; i < nPts; i++) {
          const v = Number(arr[i] !== undefined ? arr[i] : 50);
          const x = px + (i * (pw / (nPts - 1)));
          const y = py + ph - (Math.max(0, v) / maxVal) * ph;
          ctx.beginPath(); ctx.arc(x, y, 9, 0, Math.PI * 2);
          ctx.fillStyle = col; ctx.fill();
          ctx.strokeStyle = "#FFFFFF"; ctx.lineWidth = 3; ctx.stroke();
        }
      };
      drawSeries(d1, c1, ct.startsWith("area"));
      if (ct === "lineMulti" || ct === "areaStacked" || (customData && customData.series && customData.series.length > 1)) {
        drawSeries(d2, c2, ct === "areaStacked");
      }
      cats.forEach((lb, i) => {
        ctx.fillStyle = "#334155"; ctx.font = '20px "Khmer OS Siemreap", sans-serif'; ctx.textAlign = "center";
        ctx.fillText(lb, px + i * (pw / Math.max(1, nPts - 1)), py + ph + 42);
      });
    } else {
      for (let g = 0; g <= 4; g++) {
        const gy = py + (ph * g / 4);
        ctx.strokeStyle = "#E2E8F0"; ctx.lineWidth = 2;
        ctx.beginPath(); ctx.moveTo(px, gy); ctx.lineTo(px + pw, gy); ctx.stroke();
      }
      const step = pw / Math.max(1, cats.length);
      const barW = Math.max(24, Math.min(68, step * 0.30));
      cats.forEach((lb, i) => {
        const gx = px + i * step + step * 0.18;
        const v1 = Number(d1[i] !== undefined ? d1[i] : 50);
        const v2 = Number(d2[i] !== undefined ? d2[i] : 40);
        const h1 = (Math.max(0, v1) / maxVal) * ph;
        const h2 = (Math.max(0, v2) / maxVal) * ph;
        ctx.fillStyle = c1;
        ctx.fillRect(gx, py + ph - h1, barW, h1);
        ctx.fillStyle = c2;
        ctx.fillRect(gx + barW + 8, py + ph - h2, barW, h2);
        ctx.fillStyle = "#334155"; ctx.font = '20px "Khmer OS Siemreap", sans-serif'; ctx.textAlign = "center";
        ctx.fillText(lb, gx + barW + 4, py + ph + 42);
      });
    }

    return canvas.toDataURL("image/png").split(",")[1];
  }

  async function insertVisualInWord(tplKey, customWaText, customChartData) {
    const spec = BY_ID[tplKey];
    let ooxml = null;

    if (spec && spec.kind === "wordart") {
      ooxml = VthoeurnOoxml.buildEditableWordArtOoxml(spec, customWaText);
    } else if (spec && spec.kind === "chart" && spec.base) {
      if (customChartData && global.VthoeurnChartEditor) {
        ooxml = global.VthoeurnChartEditor.buildWordChartOoxmlWithData(spec, customChartData);
      } else {
        const base = (global.VTHOEURN_TEMPLATES || {})[spec.base];
        ooxml = spec.id === spec.base ? base : VthoeurnOoxml.buildChartOoxmlFromTemplate(base, spec);
      }
    } else if (global.VTHOEURN_TEMPLATES && global.VTHOEURN_TEMPLATES[tplKey]) {
      ooxml = global.VTHOEURN_TEMPLATES[tplKey];
    } else if (spec) {
      if (spec.kind === "smartart") ooxml = VthoeurnOoxml.buildSmartArtOoxml(spec);
      else if (spec.kind === "shape") ooxml = VthoeurnOoxml.buildShapeOoxml(spec);
      else if (spec.kind === "icon") ooxml = VthoeurnOoxml.buildIconOoxml(spec);
    }

    if (!ooxml) throw new Error("រកមិនឃើញគំរូក្រាហ្វិក " + tplKey);

    await Word.run(async (context) => {
      const sel = context.document.getSelection();
      const r = sel.getRange(Word.RangeLocation.end);
      r.insertOoxml(ooxml, Word.InsertLocation.replace);
      await context.sync();
    });
  }

  async function insertVisualInPowerPoint(tplKey, customWaText, customChartData, mode) {
    const spec = BY_ID[tplKey];
    if (!spec) throw new Error("រកមិនឃើញគំរូក្រាហ្វិក " + tplKey);

    if (spec.kind === "chart") {
      if (mode === "nativeSlide" && global.VthoeurnChartEditor) {
        const b64Pptx = global.VthoeurnChartEditor.buildNativeChartPptxBase64(spec, customChartData);
        await PowerPoint.run(async (context) => {
          context.presentation.insertSlidesFromBase64(b64Pptx);
          await context.sync();
        });
        return;
      }

      const b64 = renderChartPngBase64(spec, customChartData);
      await new Promise((resolve, reject) => {
        Office.context.document.setSelectedDataAsync(
          b64,
          { coercionType: Office.CoercionType.Image, imageLeft: 120, imageTop: 95, imageWidth: 720, imageHeight: 432 },
          (res) => {
            if (res.status === Office.AsyncResultStatus.Succeeded) resolve();
            else reject(new Error(res.error && res.error.message ? res.error.message : "សូមចុចលើផ្ទៃ Slide ខាងក្រៅ TextBox រួចសាកល្បងម្តងទៀត"));
          }
        );
      });
      return;
    }

    await PowerPoint.run(async (context) => {
      const slides = context.presentation.getSelectedSlides();
      slides.load("items");
      await context.sync();
      let slide = slides.items[0];
      if (!slide) {
        const allSlides = context.presentation.slides;
        allSlides.load("items");
        await context.sync();
        slide = allSlides.items[0];
      }
      if (!slide) throw new Error("រកមិនឃើញ Slide ទេ");

      const addBox = (x, y, w, h, fillHex, lineHex, text, fontSize, textColor, bold, shapeType) => {
        const sh = shapeType
          ? slide.shapes.addGeometricShape(shapeType, { left: x, top: y, width: w, height: h })
          : slide.shapes.addTextBox(text || "", { left: x, top: y, width: w, height: h });
        if (fillHex) sh.fill.setSolidColor(fillHex);
        else sh.fill.clear();
        if (lineHex) {
          sh.lineFormat.color = lineHex;
          sh.lineFormat.weight = 1.5;
          sh.lineFormat.visible = true;
        } else {
          sh.lineFormat.visible = false;
        }
        if (text !== undefined && text !== null) {
          sh.textFrame.textRange.text = text;
          const f = sh.textFrame.textRange.font;
          f.name = "Khmer OS Siemreap";
          f.size = fontSize || 13;
          f.color = textColor || "#FFFFFF";
          f.bold = !!bold;
          sh.textFrame.textRange.paragraphFormat.horizontalAlignment = PowerPoint.ParagraphHorizontalAlignment.center;
        }
        return sh;
      };

      if (spec.kind === "wordart") {
        const txt = (customWaText && customWaText.trim()) ? customWaText.trim() : (spec.title || "ចំណងជើងទំនើប");
        const darkBg = (spec.id === "wa_darkPill" || spec.id === "wa_slant" || spec.id === "wa_neonBlue" || spec.id === "wa_neonGreen" || spec.id === "wa_neonPink");
        const fill = darkBg ? (spec.id === "wa_darkPill" ? "#1B4A8B" : (spec.id === "wa_slant" ? "#1F8D43" : "#141B28")) : ((spec.id === "wa_framedTitle" || spec.id === "wa_khmerDouble") ? "#FAF6F0" : null);
        const line = (darkBg || spec.id === "wa_framedTitle" || spec.id === "wa_khmerDouble") ? bgrToCss(spec.c2) : null;
        const tb = addBox(140, 180, 680, 96, fill, line, txt, 30, bgrToCss(spec.c1), true, null);
        tb.textFrame.textRange.font.name = "Khmer OS Muol Light";
      } else if (spec.kind === "icon") {
        addBox(440, 220, 56, 56, bgrToCss(spec.c1), null, spec.glyph || "★", 24, "#FFFFFF", true, PowerPoint.GeometricShapeType.ellipse);
      } else if (spec.kind === "shape") {
        const ly = spec.layout || "callout";
        const c1 = bgrToCss(spec.c1), c2 = bgrToCss(spec.c2 || spec.c1), c3 = bgrToCss(spec.c3 || 0x222222);
        if (ly === "badge" || ly === "star" || ly === "hex") {
          const st = ly === "star" ? PowerPoint.GeometricShapeType.star8 : (ly === "hex" ? PowerPoint.GeometricShapeType.hexagon : PowerPoint.GeometricShapeType.roundRectangle);
          addBox(340, 210, ly === "badge" ? 200 : 100, ly === "badge" ? 44 : 100, c1, c2 !== c1 ? c2 : null, spec.title, 14, c3, true, st);
        } else {
          const st = ly === "cloud" ? PowerPoint.GeometricShapeType.cloudCallout : PowerPoint.GeometricShapeType.roundRectangle;
          addBox(120, 180, 720, 118, c1, c2, null, 14, c3, false, st);
          if (ly !== "cloud") addBox(120, 180, 12, 118, c2, null, null, 12, c2, false, PowerPoint.GeometricShapeType.rectangle);
          const tb = addBox(144, 190, 680, 98, null, null, spec.title + "\r" + (spec.body || ""), 15, ly === "banner" || ly === "split" || ly === "arrowTag" ? "#FFFFFF" : c3, true, null);
          tb.textFrame.textRange.paragraphFormat.horizontalAlignment = PowerPoint.ParagraphHorizontalAlignment.left;
        }
      } else if (spec.kind === "smartart") {
        const items = spec.items || ["១", "២", "៣", "៤"];
        const cols = [bgrToCss(spec.c1), bgrToCss(spec.c2), bgrToCss(spec.c3), bgrToCss(spec.c4 || spec.c1), "#743EB8", "#0E888A"];
        const n = Math.min(items.length, 6);
        const ly = spec.layout || "chevron3";
        if (ly === "vertFlow4" || ly === "vTimeline5" || ly === "funnel5" || ly === "invPyramid") {
          const rh = Math.min(72, 340 / n - 10);
          for (let i = 0; i < n; i++) {
            const w = (ly === "funnel5" || ly === "invPyramid") ? Math.max(240, 740 - i * 95) : 740;
            const x = (960 - w) / 2;
            addBox(x, 110 + i * (rh + 12), w, rh, cols[i % cols.length], null, items[i], 14, "#FFFFFF", true, PowerPoint.GeometricShapeType.roundRectangle);
          }
        } else if (ly === "swot" || ly === "priorityMatrix" || ly === "pdca") {
          for (let i = 0; i < Math.min(4, n); i++) {
            const x = i % 2 === 0 ? 110 : 495;
            const y = i < 2 ? 120 : 285;
            addBox(x, y, 360, 145, cols[i % cols.length], null, items[i] + "\r• ចំណុចសំខាន់...", 14, "#FFFFFF", true, PowerPoint.GeometricShapeType.roundRectangle);
          }
        } else {
          const gap = 14, bw = (820 - gap * (n - 1)) / n;
          for (let i = 0; i < n; i++) {
            addBox(70 + i * (bw + gap), 190, bw, 130, cols[i % cols.length], null, items[i], 13, "#FFFFFF", true, PowerPoint.GeometricShapeType.roundRectangle);
          }
        }
      }

      await context.sync();
    });
  }

  function renderVisualCatalogUI(onPick) {
    const container = document.getElementById("visualCatalogMount");
    if (!container) return;

    const i18n = global.VthoeurnMacI18n;
    const t = (kh, en) => (i18n ? i18n.t(kh, en) : kh);
    const fmt = (lbl) => (i18n ? i18n.formatMixedLabel(lbl) : lbl);

    const groups = [
      { kind: "smartart", chipKh: "SmartArt", chipEn: "SmartArt", title: t("SmartArt & Flowchart (37)", "SmartArt & Flowchart (37)"), cols: 2 },
      { kind: "chart", chipKh: "Chart", chipEn: "Chart", title: t("Chart ស្អាតៗ (+Excel) (36)", "Charts (+Excel Data) (36)"), cols: 2 },
      { kind: "shape", chipKh: "Shape", chipEn: "Shape", title: t("Shape & Callout (56)", "Shapes & Callouts (56)"), cols: 2 },
      { kind: "icon", chipKh: "Icons", chipEn: "Icons", title: t("Icons វិជ្ជាជីវៈ (48)", "Professional Icons (48)"), cols: 4 },
      { kind: "wordart", chipKh: "WordArt", chipEn: "WordArt", title: t("WordArt ទំនើប (35)", "Modern WordArt (35)"), cols: 2 }
    ];

    let activeFilter = "all";

    container.innerHTML = `
      <div class="search-stack">
        <input id="visualSearchInput" class="search-inp" type="text" placeholder="${t("🔍 ស្វែងរកក្រាហ្វិក (SWOT, Funnel, Pie)...", "🔍 Search visuals (SWOT, Funnel, Pie)...")}" />
        <input id="wordArtCustomText" class="search-inp" type="text" placeholder="${t("✏️ អក្សរ WordArt (ទុកទទេប្រើលំនាំដើម)...", "✏️ Custom WordArt text (optional)...")}" />
      </div>
      <div class="chip-bar" id="visualChipBar">
        <button type="button" class="chip-btn active" data-vis-filter="all">${t("ទាំងអស់ (212)", "All (212)")}</button>
        ${groups.map(g => `<button type="button" class="chip-btn" data-vis-filter="${g.kind}">${t(g.chipKh, g.chipEn)}</button>`).join("")}
      </div>
      <div id="visualGroupsWrap"></div>
    `;

    const wrap = document.getElementById("visualGroupsWrap");

    groups.forEach((grp, idx) => {
      const sub = document.createElement("div");
      sub.className = "sub-group";
      sub.setAttribute("data-vis-kind", grp.kind);
      const list = ITEMS.filter(it => it.kind === grp.kind);

      const header = document.createElement("div");
      header.className = "vis-acc-hdr";
      header.innerHTML = `<span class="vis-grp-title">${grp.title}</span><span class="vis-chev">${idx === 0 ? "▾" : "▸"}</span>`;
      const grid = document.createElement("div");
      grid.className = `btn-grid-${grp.cols}` + (idx === 0 ? "" : " hidden");

      header.addEventListener("click", () => {
        const isHidden = grid.classList.toggle("hidden");
        header.querySelector(".vis-chev").textContent = isHidden ? "▸" : "▾";
      });

      list.forEach(it => {
        const btn = document.createElement("button");
        btn.type = "button";
        btn.className = "btn vis-item" + (it.kind === "icon" ? " vis-item-icon" : "");
        btn.setAttribute("data-tpl", it.id);
        btn.setAttribute("data-raw-label", it.label);
        btn.setAttribute("data-label", (it.label + " " + (it.title || "") + " " + it.kind).toLowerCase());
        const dotColor = bgrToCss(it.c1);
        const icoSpan = it.kind === "icon"
          ? `<span class="vis-ico-pill" style="background:${dotColor}">${it.glyph}</span>`
          : `<span class="vis-dot" style="background:${dotColor}"></span>`;
        btn.innerHTML = `${icoSpan}<span class="vis-lbl">${fmt(it.label)}</span>`;
        btn.addEventListener("click", () => {
          const waTxt = (document.getElementById("wordArtCustomText") || {}).value || "";
          onPick(it.id, waTxt);
        });
        grid.appendChild(btn);
      });

      sub.appendChild(header);
      sub.appendChild(grid);
      wrap.appendChild(sub);
    });

    function applyFilterAndSearch() {
      const searchInp = document.getElementById("visualSearchInput");
      const q = searchInp ? searchInp.value.trim().toLowerCase() : "";
      wrap.querySelectorAll(".sub-group").forEach(sg => {
        const kind = sg.getAttribute("data-vis-kind");
        const grid = sg.querySelector("[class*='btn-grid']");
        const chev = sg.querySelector(".vis-chev");
        const kindMatches = activeFilter === "all" || activeFilter === kind;
        if (!kindMatches) {
          sg.classList.add("hidden");
          return;
        }
        sg.classList.remove("hidden");
        let matches = 0;
        sg.querySelectorAll(".vis-item").forEach(b => {
          const ok = !q || (b.getAttribute("data-label") || "").includes(q);
          b.style.display = ok ? "" : "none";
          if (ok) matches++;
        });
        if (q) {
          sg.classList.toggle("hidden", matches === 0);
          if (grid) grid.classList.toggle("hidden", matches === 0);
          if (chev) chev.textContent = matches > 0 ? "▾" : "▸";
        } else if (activeFilter !== "all") {
          if (grid) grid.classList.remove("hidden");
          if (chev) chev.textContent = "▾";
        }
      });
    }

    const chipBar = document.getElementById("visualChipBar");
    if (chipBar) {
      chipBar.querySelectorAll(".chip-btn").forEach(chip => {
        chip.addEventListener("click", () => {
          activeFilter = chip.getAttribute("data-vis-filter") || "all";
          chipBar.querySelectorAll(".chip-btn").forEach(c => c.classList.toggle("active", c === chip));
          applyFilterAndSearch();
        });
      });
    }

    const searchInp = document.getElementById("visualSearchInput");
    if (searchInp) {
      searchInp.addEventListener("input", applyFilterAndSearch);
    }
  }

  function refreshVisualCatalogLabels() {
    const i18n = global.VthoeurnMacI18n;
    if (!i18n) return;
    const t = (kh, en) => i18n.t(kh, en);
    const titles = {
      smartart: t("SmartArt & Flowchart (37)", "SmartArt & Flowchart (37)"),
      chart: t("Chart ស្អាតៗ (+Excel) (36)", "Charts (+Excel Data) (36)"),
      shape: t("Shape & Callout (56)", "Shapes & Callouts (56)"),
      icon: t("Icons វិជ្ជាជីវៈ (48)", "Professional Icons (48)"),
      wordart: t("WordArt ទំនើប (35)", "Modern WordArt (35)")
    };
    const allChip = document.querySelector('#visualChipBar [data-vis-filter="all"]');
    if (allChip) allChip.textContent = t("ទាំងអស់ (212)", "All (212)");

    document.querySelectorAll(".sub-group[data-vis-kind]").forEach(sg => {
      const k = sg.getAttribute("data-vis-kind");
      const titleEl = sg.querySelector(".vis-grp-title");
      if (titleEl && titles[k]) titleEl.textContent = titles[k];
      sg.querySelectorAll(".vis-item[data-raw-label]").forEach(b => {
        const lblEl = b.querySelector(".vis-lbl");
        if (lblEl) lblEl.textContent = i18n.formatMixedLabel(b.getAttribute("data-raw-label"));
      });
    });
  }

  global.VthoeurnVisualCatalog = {
    ITEMS,
    BY_ID,
    renderChartPngBase64,
    insertVisualInWord,
    insertVisualInPowerPoint,
    renderVisualCatalogUI,
    refreshVisualCatalogLabels
  };
})(window);
