/* global Office, Word, PowerPoint, VthoeurnChartEditor */
(function (global) {
  "use strict";

  const SLIDE_THEMES = [
    // 1-15: Admin & Law
    { id: "st_01", cat: "admin", label: "១. ហូលឈាមជ្រូក-មាស (UME Classic)", dk: "#4A141D", dk2: "#330B12", lt: "#FAF6EE", acc: "#C99A2E", accSoft: "#E6C973", titleLt: "#6B1E2A", pat: 0 },
    { id: "st_02", cat: "admin", label: "២. ហូលក្រហមរាជវង្ស-មាស (Royal Crimson)", dk: "#6B1220", dk2: "#450913", lt: "#FDF8F0", acc: "#D4AF37", accSoft: "#F0D77B", titleLt: "#6B1220", pat: 1 },
    { id: "st_03", cat: "admin", label: "៣. ហូលក្រហមឥដ្ឋ-សំរិទ្ធ (Terracotta Bronze)", dk: "#6E2418", dk2: "#48150D", lt: "#FBF5EE", acc: "#D98A3C", accSoft: "#F2BA7E", titleLt: "#6E2418", pat: 3 },
    { id: "st_04", cat: "admin", label: "៤. ហូលត្នោតខ្មែរ-មាស (Khmer Mahogany)", dk: "#3E1F14", dk2: "#26110A", lt: "#F9F5EC", acc: "#C89B3C", accSoft: "#E8C87A", titleLt: "#4E281A", pat: 2 },
    { id: "st_05", cat: "admin", label: "៥. ហូលផ្កាឈូកចាស់-មាស (Heritage Rose)", dk: "#5C1D35", dk2: "#3C1021", lt: "#FCF6F8", acc: "#E0B450", accSoft: "#F4D98E", titleLt: "#5C1D35", pat: 5 },
    { id: "st_06", cat: "admin", label: "៦. ហូលក្រហមភ្នំពេញ-ប្រាក់ (Capital Ruby)", dk: "#52101A", dk2: "#32070E", lt: "#FAF7F4", acc: "#D8C7A8", accSoft: "#EFE3CE", titleLt: "#52101A", pat: 6 },
    { id: "st_07", cat: "admin", label: "៧. ហូលរដ្ឋធម្មនុញ្ញ-មាស (Constitution Garnet)", dk: "#5A1927", dk2: "#3A0D16", lt: "#FCF7F1", acc: "#D9A438", accSoft: "#F1CE7C", titleLt: "#5A1927", pat: 7 },
    { id: "st_08", cat: "admin", label: "៨. ហូលក្រហមត្បូងទទឹម-ប្រាក់ (Ruby Parchment)", dk: "#631524", dk2: "#3E0B15", lt: "#FDF9F5", acc: "#C9B38C", accSoft: "#E7D7BA", titleLt: "#631524", pat: 4 },
    { id: "st_09", cat: "admin", label: "៩. ហូលឈើគ្រញូង-មាស (Rosewood Decree)", dk: "#481B18", dk2: "#2C0F0D", lt: "#FAF6F0", acc: "#DCAA44", accSoft: "#F3D082", titleLt: "#481B18", pat: 0 },
    { id: "st_10", cat: "admin", label: "១០. ហូលក្រហមទុំ-ទឹកមាស (Imperial Vermilion)", dk: "#731C1C", dk2: "#4A0F0F", lt: "#FEF8F4", acc: "#E4B648", accSoft: "#F7DA8C", titleLt: "#731C1C", pat: 2 },
    { id: "st_11", cat: "admin", label: "១១. ហូលនីតិរដ្ឋ-សំរិទ្ធ (Justice Bronze)", dk: "#3B1A20", dk2: "#220D11", lt: "#F8F5F3", acc: "#C89448", accSoft: "#E7C080", titleLt: "#3B1A20", pat: 3 },
    { id: "st_12", cat: "admin", label: "១២. ហូលសភារដ្ឋ-មាស (Civic Maroon)", dk: "#56162E", dk2: "#360B1B", lt: "#FCF6F9", acc: "#DFAF46", accSoft: "#F4D588", titleLt: "#56162E", pat: 1 },
    { id: "st_13", cat: "admin", label: "១៣. ហូលព្រះខ័ន-មាស (Sovereign Wine)", dk: "#42101B", dk2: "#27080F", lt: "#FAF7F2", acc: "#E0B442", accSoft: "#F5D882", titleLt: "#42101B", pat: 6 },
    { id: "st_14", cat: "admin", label: "១៤. ហូលបុរាណកណ្ដាល-មាស (Archive Claret)", dk: "#60222A", dk2: "#3D1319", lt: "#FBF7F5", acc: "#CF9F3C", accSoft: "#EBCA7C", titleLt: "#60222A", pat: 5 },
    { id: "st_15", cat: "admin", label: "១៥. ហូលក្រហមអង្គរ-ភ្លុក (Angkor Crimson)", dk: "#6B1C14", dk2: "#440F0A", lt: "#FCF6EE", acc: "#D8A83A", accSoft: "#F1CE7A", titleLt: "#6B1C14", pat: 7 },

    // 16-30: Economics & Business
    { id: "st_16", cat: "econ", label: "១៦. ហូលខៀវរាជវង្ស-មាស (Royal Navy Gold)", dk: "#102A54", dk2: "#091A36", lt: "#F4F7FC", acc: "#D4A024", accSoft: "#F0CA6C", titleLt: "#102A54", pat: 0 },
    { id: "st_17", cat: "econ", label: "១៧. ហូលខៀវកណ្តៀង-ប្រាក់ (Sapphire Silver)", dk: "#143B70", dk2: "#0B2345", lt: "#F5F9FF", acc: "#8AB8E6", accSoft: "#C4DFF8", titleLt: "#143B70", pat: 1 },
    { id: "st_18", cat: "econ", label: "១៨. ហូលទឹកសមុទ្រជ្រៅ-មាស (Deep Teal Gold)", dk: "#0C3B47", dk2: "#06242C", lt: "#F3FAFA", acc: "#D6A63A", accSoft: "#F0CE78", titleLt: "#0C3B47", pat: 4 },
    { id: "st_19", cat: "econ", label: "១៩. ហូលខៀវយប់ជ្រៅ-មាស (Midnight Indigo)", dk: "#1B234A", dk2: "#101530", lt: "#F6F7FB", acc: "#E2B34B", accSoft: "#F5D585", titleLt: "#1B234A", pat: 7 },
    { id: "st_20", cat: "econ", label: "២០. ហូលខៀវបូព៌ា-សំរិទ្ធ (Cerulean Heritage)", dk: "#184C78", dk2: "#0E304F", lt: "#F4F8FC", acc: "#C78D3B", accSoft: "#E6B976", titleLt: "#184C78", pat: 2 },
    { id: "st_21", cat: "econ", label: "២១. ហូលទន្លេមេគង្គ-មាស (Mekong Cyan Gold)", dk: "#0D4A5E", dk2: "#072F3C", lt: "#F2F9FB", acc: "#E0B23F", accSoft: "#F4D37C", titleLt: "#0D4A5E", pat: 3 },
    { id: "st_22", cat: "econ", label: "២២. ហូលធនាគារខៀវ-មាស (Finance Cobalt)", dk: "#16386E", dk2: "#0B2145", lt: "#F4F8FD", acc: "#DAA938", accSoft: "#F2CE7A", titleLt: "#16386E", pat: 6 },
    { id: "st_23", cat: "econ", label: "២៣. ហូលហិរញ្ញវត្ថុ-ស្ពាន់ (Capital Azure Copper)", dk: "#1A4462", dk2: "#0E2A3D", lt: "#F5F9FC", acc: "#D88F48", accSoft: "#EFC088", titleLt: "#1A4462", pat: 5 },
    { id: "st_24", cat: "econ", label: "២៤. ហូលអាជីវកម្មខៀវចាស់-មាស (Corporate Navy)", dk: "#0E2344", dk2: "#071328", lt: "#F6F8FB", acc: "#E2B448", accSoft: "#F6D888", titleLt: "#0E2344", pat: 0 },
    { id: "st_25", cat: "econ", label: "២៥. ហូលនាវាចរ-សំរិទ្ធ (Maritime Teal)", dk: "#114954", dk2: "#092D34", lt: "#F2FAFB", acc: "#CFA042", accSoft: "#ECC87E", titleLt: "#114954", pat: 4 },
    { id: "st_26", cat: "econ", label: "២៦. ហូលពាណិជ្ជកម្ម-ខៀវស្រាល (Commerce Sky)", dk: "#1E5280", dk2: "#113250", lt: "#F4F9FD", acc: "#E5B84B", accSoft: "#F7D98B", titleLt: "#1E5280", pat: 1 },
    { id: "st_27", cat: "econ", label: "២៧. ហូលយុទ្ធសាស្ត្រ-ទឹកប្រាក់ (Strategy Slate)", dk: "#203554", dk2: "#122036", lt: "#F5F7FA", acc: "#A8C5E5", accSoft: "#D4E5F7", titleLt: "#203554", pat: 3 },
    { id: "st_28", cat: "econ", label: "២៨. ហូលសេដ្ឋកិច្ច-បៃតងខៀវ (Macro Aqua)", dk: "#0E4259", dk2: "#072938", lt: "#F3F9FC", acc: "#E0AE3C", accSoft: "#F4D17C", titleLt: "#0E4259", pat: 2 },
    { id: "st_29", cat: "econ", label: "២៩. ហូលសហគ្រិន-មាស (Enterprise Indigo)", dk: "#232B5E", dk2: "#141A3D", lt: "#F6F7FC", acc: "#D8A73A", accSoft: "#F1CE7C", titleLt: "#232B5E", pat: 7 },
    { id: "st_30", cat: "econ", label: "៣០. ហូលទីផ្សារ-ខៀវទឹកប៊ិច (Market Ultramarine)", dk: "#163072", dk2: "#0B1B48", lt: "#F4F6FD", acc: "#E2B548", accSoft: "#F6D98A", titleLt: "#163072", pat: 6 },

    // 31-45: Academic & Research
    { id: "st_31", cat: "acad", label: "៣១. ហូលបៃតងមរកត-មាស (Emerald Gold)", dk: "#0E402D", dk2: "#08271B", lt: "#F3FAF6", acc: "#D4A738", accSoft: "#EED07A", titleLt: "#0E402D", pat: 0 },
    { id: "st_32", cat: "acad", label: "៣២. ហូលបៃតងព្រៃឈើ-សំរិទ្ធ (Forest Jade)", dk: "#1B4D24", dk2: "#103016", lt: "#F5FAF4", acc: "#C99A3B", accSoft: "#E8C478", titleLt: "#1B4D24", pat: 5 },
    { id: "st_33", cat: "acad", label: "៣៣. ហូលបៃតងអូលីវ-មាស (Khmer Olive Gold)", dk: "#2F4216", dk2: "#1D290D", lt: "#F8FAF2", acc: "#D8A838", accSoft: "#F0CE78", titleLt: "#2F4216", pat: 1 },
    { id: "st_34", cat: "acad", label: "៣៤. ហូលត្បូងបៃតង-ប្រាក់ (Jade Mint)", dk: "#0F4F48", dk2: "#08312D", lt: "#F3FBFA", acc: "#7AD1BD", accSoft: "#B6EBE0", titleLt: "#0F4F48", pat: 4 },
    { id: "st_35", cat: "acad", label: "៣៥. ហូលស្លឹកត្នោត-មាស (Palm Leaf Gold)", dk: "#1F4A32", dk2: "#122E1F", lt: "#F6FAF7", acc: "#E5B84B", accSoft: "#F6D98A", titleLt: "#1F4A32", pat: 6 },
    { id: "st_36", cat: "acad", label: "៣៦. ហូលបៃតងប្រាសាទ-សំរិទ្ធ (Moss Bronze)", dk: "#2A3E2B", dk2: "#1A281B", lt: "#F7F8F4", acc: "#C98B45", accSoft: "#E6B880", titleLt: "#2A3E2B", pat: 7 },
    { id: "st_37", cat: "acad", label: "៣៧. ហូលស្រាវជ្រាវ-បៃតងស្រស់ (Scholar Viridian)", dk: "#12543B", dk2: "#093424", lt: "#F3FBF8", acc: "#DCA93E", accSoft: "#F3D07E", titleLt: "#12543B", pat: 3 },
    { id: "st_38", cat: "acad", label: "៣៨. ហូលវិទ្យាសាស្ត្រ-ខៀវបៃតង (Science Verdigris)", dk: "#14504A", dk2: "#0A312D", lt: "#F2FAFA", acc: "#E0B446", accSoft: "#F5D886", titleLt: "#14504A", pat: 2 },
    { id: "st_39", cat: "acad", label: "៣៩. ហូលបណ្ឌិត្យសភា-មាស (Academy Pine)", dk: "#153B28", dk2: "#0A2417", lt: "#F4F9F6", acc: "#D4A23A", accSoft: "#EECA7A", titleLt: "#153B28", pat: 0 },
    { id: "st_40", cat: "acad", label: "៤០. ហូលធម្មជាតិ-មាសភ្លឺ (Botanical Sage Gold)", dk: "#2D4B34", dk2: "#1A2E1F", lt: "#F6FAF6", acc: "#DFB148", accSoft: "#F4D486", titleLt: "#2D4B34", pat: 5 },
    { id: "st_41", cat: "acad", label: "៤១. ហូលគរុកោសល្យ-សំរិទ្ធ (Pedagogy Cypress)", dk: "#1C422B", dk2: "#10291A", lt: "#F5F9F6", acc: "#CA9442", accSoft: "#E8BE7E", titleLt: "#1C422B", pat: 1 },
    { id: "st_42", cat: "acad", label: "៤២. ហូលបរិស្ថាន-ទឹកមាស (Eco Rainforest)", dk: "#0D4735", dk2: "#072B20", lt: "#F2FAF7", acc: "#E4B84A", accSoft: "#F6D98A", titleLt: "#0D4735", pat: 4 },
    { id: "st_43", cat: "acad", label: "៤៣. ហូលទស្សនវិជ្ជា-មាស (Philosophy Hunter)", dk: "#244028", dk2: "#142617", lt: "#F6F9F5", acc: "#D8A73C", accSoft: "#F1CF7C", titleLt: "#244028", pat: 6 },
    { id: "st_44", cat: "acad", label: "៤៤. ហូលមហាវិទ្យាល័យ-ប្រាក់ (Campus Laurel)", dk: "#1E5242", dk2: "#113328", lt: "#F4FAF8", acc: "#A8DDD0", accSoft: "#D2EFE8", titleLt: "#1E5242", pat: 7 },
    { id: "st_45", cat: "acad", label: "៤៥. ហូលវិជ្ជាជីវៈ-មាស (Thesis Moss Gold)", dk: "#294A22", dk2: "#172D13", lt: "#F7FAF4", acc: "#DFB040", accSoft: "#F3D280", titleLt: "#294A22", pat: 3 },

    // 46-60: Tech & Modern
    { id: "st_46", cat: "tech", label: "៤៦. ហូលស្វាយព្រះរាជ-មាស (Imperial Plum Gold)", dk: "#3B164A", dk2: "#240C2E", lt: "#F9F5FC", acc: "#D9A73B", accSoft: "#F2CD78", titleLt: "#3B164A", pat: 0 },
    { id: "st_47", cat: "tech", label: "៤៧. ហូលស្វាយផ្កាត្របែក-ប្រាក់ (Orchid Violet)", dk: "#4A1D5E", dk2: "#2E103B", lt: "#FAF6FC", acc: "#D6B4E8", accSoft: "#ECD8F6", titleLt: "#4A1D5E", pat: 2 },
    { id: "st_48", cat: "tech", label: "៤៨. ហូលខ្មៅប្រណីត-មាស (Charcoal Gold)", dk: "#1E222A", dk2: "#111419", lt: "#F6F7F9", acc: "#D8A83C", accSoft: "#F0CE7C", titleLt: "#1E222A", pat: 3 },
    { id: "st_49", cat: "tech", label: "៤៩. ហូលថ្មបាយ័ន-មាស (Bayon Slate Gold)", dk: "#2B3540", dk2: "#192027", lt: "#F5F7FA", acc: "#D4A438", accSoft: "#EECF78", titleLt: "#2B3540", pat: 7 },
    { id: "st_50", cat: "tech", label: "៥០. ហូលផ្កាឈូកសូត្រ-មាស (Silk Lotus Pink)", dk: "#6E2242", dk2: "#451328", lt: "#FDF6F9", acc: "#E2B555", accSoft: "#F5D892", titleLt: "#6E2242", pat: 4 },
    { id: "st_51", cat: "tech", label: "៥១. ហូលខៀវស្វាយទំនើប-មាស (Twilight Royal)", dk: "#262052", dk2: "#161233", lt: "#F6F6FB", acc: "#E0B245", accSoft: "#F4D484", titleLt: "#262052", pat: 1 },
    { id: "st_52", cat: "tech", label: "៥២. ហូលឌីជីថល-ខៀវអគ្គិសនី (Cyber Indigo)", dk: "#191B3A", dk2: "#0E0F24", lt: "#F4F5FB", acc: "#4BB8E8", accSoft: "#9AD9F5", titleLt: "#191B3A", pat: 6 },
    { id: "st_53", cat: "tech", label: "៥៣. ហូលនវានុវត្តន៍-មាស (Tech Graphite)", dk: "#222933", dk2: "#13181E", lt: "#F6F7F9", acc: "#E0A83A", accSoft: "#F4CE7A", titleLt: "#222933", pat: 5 },
    { id: "st_54", cat: "tech", label: "៥៤. ហូលបញ្ញាសិប្បនិម្មិត-ប្រាក់ (AI Obsidian Violet)", dk: "#2C1E4A", dk2: "#19102C", lt: "#F7F5FC", acc: "#9C8AE8", accSoft: "#CAC0F6", titleLt: "#2C1E4A", pat: 0 },
    { id: "st_55", cat: "tech", label: "៥៥. ហូលទិន្នន័យ-ខៀវទឹកកក (Data Steel Blue)", dk: "#24344D", dk2: "#151F2E", lt: "#F4F7FB", acc: "#6CB4E8", accSoft: "#B2D8F5", titleLt: "#24344D", pat: 4 },
    { id: "st_56", cat: "tech", label: "៥៦. ហូលវិស្វកម្ម-សំរិទ្ធ (Engineering Gunmetal)", dk: "#2E323B", dk2: "#1B1E24", lt: "#F6F7F8", acc: "#D69640", accSoft: "#EEC07E", titleLt: "#2E323B", pat: 3 },
    { id: "st_57", cat: "tech", label: "៥៧. ហូលស្វាយអាមេធីស-មាស (Amethyst Gold)", dk: "#451A57", dk2: "#290D36", lt: "#FAF6FC", acc: "#E2B248", accSoft: "#F6D68A", titleLt: "#451A57", pat: 2 },
    { id: "st_58", cat: "tech", label: "៥៨. ហូលឌីហ្សាញ-ប្រផេះកក់ក្ដៅ (Warm Taupe Gold)", dk: "#3A332E", dk2: "#221D1A", lt: "#FAF8F6", acc: "#DCA942", accSoft: "#F2CE82", titleLt: "#3A332E", pat: 7 },
    { id: "st_59", cat: "tech", label: "៥៩. ហូលស្ថាបត្យកម្ម-ខៀវប្រផេះ (Slate Teal Modern)", dk: "#1F3640", dk2: "#112026", lt: "#F4F8FA", acc: "#D8A83E", accSoft: "#F0CE7E", titleLt: "#1F3640", pat: 1 },
    { id: "st_60", cat: "tech", label: "៦០. ហូលអនាគត-មាសប្រណីត (Executive Onyx)", dk: "#161922", dk2: "#0B0D12", lt: "#F6F7F9", acc: "#E5B84B", accSoft: "#F7DA8E", titleLt: "#161922", pat: 6 },

    // 61-75: Royal Heritage & Special
    { id: "st_61", cat: "royal", label: "៦១. ហូលមាសបុរាណ-សូកូឡា (Temple Gold)", dk: "#4B310B", dk2: "#2E1D06", lt: "#FDF9EE", acc: "#E0AF3E", accSoft: "#F5D27B", titleLt: "#4B310B", pat: 3 },
    { id: "st_62", cat: "royal", label: "៦២. ហូលទឹកក្រូចសូត្រ-មាស (Saffron Silk)", dk: "#6E340A", dk2: "#461F05", lt: "#FEF8F1", acc: "#E8A838", accSoft: "#F8CC78", titleLt: "#6E340A", pat: 2 },
    { id: "st_63", cat: "royal", label: "៦៣. ហូលសំរិទ្ធអង្គរ-ភ្លុក (Angkor Bronze)", dk: "#422B18", dk2: "#291A0E", lt: "#FAF6EF", acc: "#C79348", accSoft: "#E6BD80", titleLt: "#422B18", pat: 0 },
    { id: "st_64", cat: "royal", label: "៦៤. ហូលមាសរស្មី-ត្នោត (Golden Amber)", dk: "#5E3E08", dk2: "#3B2604", lt: "#FCF8EE", acc: "#E8BA46", accSoft: "#F8DA85", titleLt: "#5E3E08", pat: 1 },
    { id: "st_65", cat: "royal", label: "៦៥. ហូលស្ពាន់បុរាណ-មាស (Copper Heritage)", dk: "#592616", dk2: "#38160C", lt: "#FCF6F2", acc: "#DDA14B", accSoft: "#F2C685", titleLt: "#592616", pat: 5 },
    { id: "st_66", cat: "royal", label: "៦៦. ហូលភ្លុកមាសស្រាល (Ivory Champagne)", dk: "#5A4520", dk2: "#382A12", lt: "#FBF9F3", acc: "#C99D3E", accSoft: "#E8C87C", titleLt: "#5A4520", pat: 6 },
    { id: "st_67", cat: "royal", label: "៦៧. ហូលផ្កាឈូកព្រះរាជ-មាស (Royal Magenta)", dk: "#641942", dk2: "#3D0D27", lt: "#FDF5FA", acc: "#E4B64C", accSoft: "#F6D88C", titleLt: "#641942", pat: 0 },
    { id: "st_68", cat: "royal", label: "៦៨. ហូលសំរិទ្ធបាយ័ន-មាស (Bayon Ochre)", dk: "#543814", dk2: "#34210A", lt: "#FCF8EF", acc: "#E0AE3E", accSoft: "#F4D17E", titleLt: "#543814", pat: 7 },
    { id: "st_69", cat: "royal", label: "៦៩. ហូលសូត្រមាសចតុមុខ (Chaktomuk Gold)", dk: "#64430B", dk2: "#3E2905", lt: "#FEF9EE", acc: "#ECBE48", accSoft: "#FAE08E", titleLt: "#64430B", pat: 2 },
    { id: "st_70", cat: "royal", label: "៧០. ហូលខ្សែសូត្រត្នោត-មាស (Silk Cocoa Gold)", dk: "#3D261C", dk2: "#24150F", lt: "#FAF6F2", acc: "#D8A440", accSoft: "#F0CA80", titleLt: "#3D261C", pat: 4 },
    { id: "st_71", cat: "royal", label: "៧១. ហូលប្រាសាទបន្ទាយស្រី (Banteay Srei Pink)", dk: "#723232", dk2: "#481D1D", lt: "#FDF6F5", acc: "#E2B24C", accSoft: "#F6D58C", titleLt: "#723232", pat: 5 },
    { id: "st_72", cat: "royal", label: "៧២. ហូលប្រាសាទព្រះវិហារ (Preah Vihear Gold)", dk: "#4C3812", dk2: "#2E2109", lt: "#FCF9F0", acc: "#DFB140", accSoft: "#F3D280", titleLt: "#4C3812", pat: 3 },
    { id: "st_73", cat: "royal", label: "៧៣. ហូលនគរវត្ត-ក្រហមទុំ (Nokor Wat Velvet)", dk: "#5C1B28", dk2: "#380E16", lt: "#FCF6F7", acc: "#E0B348", accSoft: "#F5D688", titleLt: "#5C1B28", pat: 6 },
    { id: "st_74", cat: "royal", label: "៧៤. ហូលល្ខោនខោល-មាស (Kbach Theater Gold)", dk: "#3E233A", dk2: "#251322", lt: "#FAF6F9", acc: "#E6B846", accSoft: "#F7D988", titleLt: "#3E233A", pat: 1 },
    { id: "st_75", cat: "royal", label: "៧៥. ហូលមហានគរ-មាសរាជ្យ (Maha Nokor Sovereign)", dk: "#33180B", dk2: "#1E0D05", lt: "#FCF8EF", acc: "#E8BA3E", accSoft: "#F9DC82", titleLt: "#33180B", pat: 7 },

    // 76-100: Authentic Khmer Kbach Heritage Collection (25 Templates using real Kbach 1..8 textures)
    { id: "st_76", cat: "kbach", label: "៧៦. ក្បាច់ភ្ញីពេជ្រមាស-ភ្លុក (Kbach Diamond Ivory)", dk: "#5C3D18", dk2: "#38230B", lt: "#FFFDF8", acc: "#C99A2E", accSoft: "#ECD07E", titleLt: "#5C3D18", pat: 0, tex: 1 },
    { id: "st_77", cat: "kbach", label: "៧៧. ក្បាច់ភ្ញីពេជ្រមាស-ឈាមជ្រូក (Kbach Diamond Maroon)", dk: "#4E141E", dk2: "#2F0910", lt: "#FDF9F3", acc: "#D4A438", accSoft: "#F0D27C", titleLt: "#4E141E", pat: 1, tex: 1 },
    { id: "st_78", cat: "kbach", label: "៧៨. ក្បាច់ភ្ញីពេជ្រមាស-ខៀវរាជវង្ស (Kbach Diamond Navy)", dk: "#122D5A", dk2: "#091A38", lt: "#F8FAFD", acc: "#D8A73A", accSoft: "#F2D17E", titleLt: "#122D5A", pat: 3, tex: 1 },
    { id: "st_79", cat: "kbach", label: "៧៩. ក្បាច់ផ្កាចន្ទន៍សូត្រ-សំរិទ្ធ (Phka Chan Bronze)", dk: "#5A3516", dk2: "#361E0A", lt: "#FFFDF7", acc: "#C98D32", accSoft: "#E8BE78", titleLt: "#5A3516", pat: 2, tex: 2 },
    { id: "st_80", cat: "kbach", label: "៨០. ក្បាច់ផ្កាចន្ទន៍សូត្រ-ត្នោតមាស (Phka Chan Espresso)", dk: "#3F2212", dk2: "#241108", lt: "#FCF8F1", acc: "#D6A238", accSoft: "#F0CA7A", titleLt: "#3F2212", pat: 0, tex: 2 },
    { id: "st_81", cat: "kbach", label: "៨១. ក្បាច់ផ្កាចន្ទន៍សូត្រ-បៃតងមរកត (Phka Chan Emerald)", dk: "#104430", dk2: "#08281B", lt: "#F6FBF8", acc: "#D4A43A", accSoft: "#EED07C", titleLt: "#104430", pat: 5, tex: 2 },
    { id: "st_82", cat: "kbach", label: "៨២. ក្បាច់ផ្កាឈូកភ្លុក-មាសស្រាល (Ivory Lotus Champagne)", dk: "#584422", dk2: "#362811", lt: "#FFFDF6", acc: "#C89C3C", accSoft: "#E8C87A", titleLt: "#584422", pat: 6, tex: 3 },
    { id: "st_83", cat: "kbach", label: "៨៣. ក្បាច់ផ្កាឈូកភ្លុក-ខៀវកណ្តៀង (Lotus Sapphire)", dk: "#163D72", dk2: "#0B2244", lt: "#F8FAFF", acc: "#D8A83A", accSoft: "#F2D07E", titleLt: "#163D72", pat: 4, tex: 3 },
    { id: "st_84", cat: "kbach", label: "៨៤. ក្បាច់ផ្កាឈូកភ្លុក-ក្រហមទុំ (Lotus Royal Velvet)", dk: "#5E1928", dk2: "#380D16", lt: "#FDF8F9", acc: "#DEB044", accSoft: "#F4D584", titleLt: "#5E1928", pat: 7, tex: 3 },
    { id: "st_85", cat: "kbach", label: "៨៥. ក្បាច់អង្គរមាសសុទ្ធ (Angkor Gold Classic)", dk: "#6B430C", dk2: "#422806", lt: "#FFFCF2", acc: "#E5AA28", accSoft: "#F7D174", titleLt: "#6B430C", pat: 3, tex: 4 },
    { id: "st_86", cat: "kbach", label: "៨៦. ក្បាច់អង្គរមាស-ឈាមជ្រូក (Angkor Crimson Gold)", dk: "#56161C", dk2: "#330B0F", lt: "#FDF8EE", acc: "#E0A930", accSoft: "#F5D07A", titleLt: "#56161C", pat: 0, tex: 4 },
    { id: "st_87", cat: "kbach", label: "៨៧. ក្បាច់អង្គរមាស-បៃតងប្រាសាទ (Angkor Temple Jade)", dk: "#164732", dk2: "#0B2B1D", lt: "#F7FBF6", acc: "#DFA832", accSoft: "#F4CE7C", titleLt: "#164732", pat: 1, tex: 4 },
    { id: "st_88", cat: "kbach", label: "៨៨. ក្បាច់សសរវត្តខ្មែរ-ឈាមជ្រូកមាស (Temple Pillar Maroon)", dk: "#4A1014", dk2: "#2C070A", lt: "#FCF7F0", acc: "#D9A238", accSoft: "#F2CC7C", titleLt: "#4A1014", pat: 6, tex: 5 },
    { id: "st_89", cat: "kbach", label: "៨៩. ក្បាច់សសរវត្តខ្មែរ-ក្រហមរាជវង្ស (Temple Pillar Crimson)", dk: "#61131B", dk2: "#3B090F", lt: "#FDF7F2", acc: "#E2AF40", accSoft: "#F6D582", titleLt: "#61131B", pat: 3, tex: 5 },
    { id: "st_90", cat: "kbach", label: "៩០. ក្បាច់សសរវត្តខ្មែរ-ខៀវរាជ្យ (Temple Pillar Indigo)", dk: "#1A2552", dk2: "#0E1533", lt: "#F6F8FC", acc: "#DCA93E", accSoft: "#F3D080", titleLt: "#1A2552", pat: 7, tex: 5 },
    { id: "st_91", cat: "kbach", label: "៩១. ក្បាច់សសរវត្តខ្មែរ-ខ្មៅមាស (Temple Pillar Obsidian)", dk: "#241818", dk2: "#120B0B", lt: "#FAF7F4", acc: "#E4B242", accSoft: "#F6D686", titleLt: "#241818", pat: 5, tex: 5 },
    { id: "st_92", cat: "kbach", label: "៩២. ក្បាច់ផ្កាចន្ទន៍ក្រហមមាស (Vermilion Phka Chan Gold)", dk: "#7A2410", dk2: "#4C1307", lt: "#FEF8F2", acc: "#E8B43C", accSoft: "#F9D782", titleLt: "#7A2410", pat: 2, tex: 6 },
    { id: "st_93", cat: "kbach", label: "៩៣. ក្បាច់ផ្កាចន្ទន៍ក្រហមទទឹម (Ruby Phka Chan Emboss)", dk: "#6B181A", dk2: "#420B0D", lt: "#FDF6F2", acc: "#E5B242", accSoft: "#F7D686", titleLt: "#6B181A", pat: 0, tex: 6 },
    { id: "st_94", cat: "kbach", label: "៩៤. ក្បាច់ផ្កាចន្ទន៍ទឹកក្រូចមាស (Saffron Phka Chan Silk)", dk: "#6E350E", dk2: "#441E06", lt: "#FEF9F1", acc: "#ECBA44", accSoft: "#FAD988", titleLt: "#6E350E", pat: 1, tex: 6 },
    { id: "st_95", cat: "kbach", label: "៩៥. ក្បាច់ភ្ញីអង្គរស្វាយមាស (Royal Plum Emboss Gold)", dk: "#3A163E", dk2: "#210A24", lt: "#FAF6FC", acc: "#DFAC42", accSoft: "#F5D284", titleLt: "#3A163E", pat: 6, tex: 7 },
    { id: "st_96", cat: "kbach", label: "៩៦. ក្បាច់ភ្ញីអង្គរអាមេធីស (Midnight Amethyst Kbach)", dk: "#2B1548", dk2: "#170A2B", lt: "#F8F5FC", acc: "#E4B348", accSoft: "#F7D78A", titleLt: "#2B1548", pat: 3, tex: 7 },
    { id: "st_97", cat: "kbach", label: "៩៧. ក្បាច់ភ្ញីអង្គរស្វាយសំរិទ្ធ (Sovereign Plum Bronze)", dk: "#441E38", dk2: "#280E20", lt: "#FCF7FA", acc: "#D8A346", accSoft: "#F0C982", titleLt: "#441E38", pat: 5, tex: 7 },
    { id: "st_98", cat: "kbach", label: "៩៨. ក្បាច់ស៊ុមមាសព្រះបរមរាជវាំង (Palace Trellis Plum)", dk: "#381436", dk2: "#20091E", lt: "#FAF6FB", acc: "#E2B040", accSoft: "#F6D584", titleLt: "#381436", pat: 7, tex: 8 },
    { id: "st_99", cat: "kbach", label: "៩៩. ក្បាច់ស៊ុមមាសអង្គរប្រណីត (Grand Palace Velvet)", dk: "#4B182E", dk2: "#2B0C1A", lt: "#FCF6F8", acc: "#E5B446", accSoft: "#F8D88A", titleLt: "#4B182E", pat: 6, tex: 8 },
    { id: "st_100", cat: "kbach", label: "១០០. ក្បាច់ស៊ុមមាសមហានគរ (Maha Nokor Palace Gold)", dk: "#341A12", dk2: "#1E0D08", lt: "#FCF8F0", acc: "#E8BA42", accSoft: "#FAD986", titleLt: "#341A12", pat: 0, tex: 8 }
  ];

  // Layout styles: 0=ClassicDarkCrest, 1=IvoryKbachOfficial, 2=HolSilkBorderCard, 3=LeftHolRibbon, 4=AngkorArchFrame, 5=DualToneHeader
  const COVER_BOOKS = [
    { id: "cb_01", cat: "classic", label: "១. គម្របឈាមជ្រូក-មាស (គម្រូដើម UME)", ly: 0, pat: 0, prim: "#45141A", dk: "#2B0A0E", acc: "#D4A02E", paper: "#FAF6EE", txt: "#FFFFFF", sub: "#F2D99B", motto: false },
    { id: "cb_02", cat: "classic", label: "២. គម្របហូលឈាមជ្រូក-ស៊ុមមាសពីរជាន់", ly: 4, pat: 1, prim: "#581620", dk: "#380B12", acc: "#D9AC3E", paper: "#FAF5EC", txt: "#FFFFFF", sub: "#F5DFAA", motto: false },
    { id: "cb_03", cat: "classic", label: "៣. គម្របក្រដាសភ្លុក-ក្បាច់ឈាមជ្រូក", ly: 1, pat: 0, prim: "#6B1E2A", dk: "#451018", acc: "#C99A2E", paper: "#FDFBF6", txt: "#4A141D", sub: "#6B1E2A", motto: true },
    { id: "cb_04", cat: "classic", label: "៤. គម្របស៊ុមហូលក្រហមរាជវង្ស", ly: 2, pat: 3, prim: "#6B1220", dk: "#420912", acc: "#D4A535", paper: "#FFFDF8", txt: "#4E1019", sub: "#7A2430", motto: false },
    { id: "cb_05", cat: "classic", label: "៥. គម្របបដាឈាមជ្រូកឆ្វេង-សំរិទ្ធ", ly: 3, pat: 2, prim: "#521822", dk: "#330D14", acc: "#CE9B32", paper: "#FAF7F2", txt: "#3D1219", sub: "#6E2430", motto: false },
    { id: "cb_06", cat: "classic", label: "៦. គម្របពីរពណ៌ឈាមជ្រូក-មាស", ly: 5, pat: 6, prim: "#4A141D", dk: "#2D0A10", acc: "#D8A73A", paper: "#FCF9F3", txt: "#3F1219", sub: "#7A2A35", motto: true },

    { id: "cb_07", cat: "royal", label: "៧. គម្របខៀវរាជវង្ស-មាស (Royal Navy)", ly: 0, pat: 0, prim: "#102A54", dk: "#081833", acc: "#D8A738", paper: "#F6F8FC", txt: "#FFFFFF", sub: "#F2D99B", motto: false },
    { id: "cb_08", cat: "royal", label: "៨. គម្របក្រដាសសភ្លឺ-ក្បាច់ខៀវមាស", ly: 1, pat: 3, prim: "#143B70", dk: "#0B2345", acc: "#C9982E", paper: "#FFFFFF", txt: "#102A54", sub: "#1E4B85", motto: true },
    { id: "cb_09", cat: "royal", label: "៩. គម្របស៊ុមហូលខៀវកណ្តៀង-ប្រាក់", ly: 2, pat: 1, prim: "#143B70", dk: "#0A2142", acc: "#D4A535", paper: "#F8FAFD", txt: "#102A54", sub: "#27518A", motto: false },
    { id: "cb_10", cat: "royal", label: "១០. គម្របខ្លោងទ្វារខៀវយប់ជ្រៅ-មាស", ly: 4, pat: 7, prim: "#18224A", dk: "#0D132E", acc: "#E0B245", paper: "#F6F7FB", txt: "#FFFFFF", sub: "#F5DD9E", motto: false },
    { id: "cb_11", cat: "royal", label: "១១. គម្របបដាទឹកសមុទ្រជ្រៅ-មាស", ly: 3, pat: 4, prim: "#0C3B47", dk: "#06232B", acc: "#D6A63A", paper: "#F6FAFA", txt: "#0C3B47", sub: "#1A5969", motto: false },
    { id: "cb_12", cat: "royal", label: "១២. គម្របពីរពណ៌ខៀវរាជវង្ស-ភ្លុក", ly: 5, pat: 2, prim: "#123463", dk: "#091D3B", acc: "#D9A83C", paper: "#FAFCFF", txt: "#102A54", sub: "#244C82", motto: true },

    { id: "cb_13", cat: "emerald", label: "១៣. គម្របបៃតងមរកត-មាស (Emerald Gold)", ly: 0, pat: 0, prim: "#0E402D", dk: "#07261A", acc: "#D8A838", paper: "#F4FAF6", txt: "#FFFFFF", sub: "#F2DA9A", motto: false },
    { id: "cb_14", cat: "emerald", label: "១៤. គម្របភ្លុក-ក្បាច់បៃតងមរកត", ly: 1, pat: 5, prim: "#134D35", dk: "#0A2E1F", acc: "#C99A2E", paper: "#FCFDFB", txt: "#0E402D", sub: "#1E6346", motto: true },
    { id: "cb_15", cat: "emerald", label: "១៥. គម្របស៊ុមហូលបៃតងព្រៃឈើ", ly: 2, pat: 1, prim: "#1B4D24", dk: "#0E2E14", acc: "#D4A438", paper: "#F9FCF8", txt: "#1B4D24", sub: "#2D6B38", motto: false },
    { id: "cb_16", cat: "emerald", label: "១៦. គម្របខ្លោងទ្វារត្បូងបៃតង-មាស", ly: 4, pat: 4, prim: "#0F4F48", dk: "#08302C", acc: "#E0B446", paper: "#F4FBFA", txt: "#FFFFFF", sub: "#F2DEAA", motto: false },
    { id: "cb_17", cat: "emerald", label: "១៧. គម្របបដាបៃតងស្លឹកត្នោត-មាស", ly: 3, pat: 6, prim: "#1F4A32", dk: "#112C1D", acc: "#D8A73A", paper: "#F7FBF8", txt: "#183D28", sub: "#2D6143", motto: false },
    { id: "cb_18", cat: "emerald", label: "១៨. គម្របពីរពណ៌បៃតងអូលីវ-មាស", ly: 5, pat: 7, prim: "#2B4218", dk: "#18260D", acc: "#D9A93E", paper: "#FAFBF6", txt: "#263B14", sub: "#456328", motto: true },

    { id: "cb_19", cat: "gold", label: "១៩. គម្របមាសប្រាសាទ-សូកូឡា (Temple Gold)", ly: 0, pat: 3, prim: "#4B310B", dk: "#2B1B05", acc: "#E2B142", paper: "#FDF9EE", txt: "#FFFFFF", sub: "#F7DF9E", motto: false },
    { id: "cb_20", cat: "gold", label: "២០. គម្របភ្លុករាជសារ-ក្បាច់មាសសុទ្ធ", ly: 1, pat: 0, prim: "#7A5414", dk: "#4A3109", acc: "#C9962B", paper: "#FFFDF5", txt: "#4B310B", sub: "#7A5414", motto: true },
    { id: "cb_21", cat: "gold", label: "២១. គម្របស៊ុមហូលទឹកក្រូចសូត្រ-មាស", ly: 2, pat: 2, prim: "#6E340A", dk: "#421E05", acc: "#E0A838", paper: "#FFFBF5", txt: "#522506", sub: "#7D3E12", motto: false },
    { id: "cb_22", cat: "gold", label: "២២. គម្របខ្លោងទ្វារសំរិទ្ធអង្គរ-មាស", ly: 4, pat: 5, prim: "#422B18", dk: "#26180C", acc: "#DDA645", paper: "#FAF6EF", txt: "#FFFFFF", sub: "#F5DCA0", motto: false },
    { id: "cb_23", cat: "gold", label: "២៣. គម្របបដាស្ពាន់បុរាណ-ភ្លុក", ly: 3, pat: 1, prim: "#592616", dk: "#36140A", acc: "#D89B42", paper: "#FCF8F4", txt: "#4A1E10", sub: "#783622", motto: false },
    { id: "cb_24", cat: "gold", label: "២៤. គម្របពីរពណ៌មាសរស្មី-ស", ly: 5, pat: 6, prim: "#5E3E08", dk: "#382404", acc: "#E5B646", paper: "#FFFDF7", txt: "#4A3006", sub: "#7A5416", motto: true },

    { id: "cb_25", cat: "modern", label: "២៥. គម្របស្វាយព្រះរាជ-មាស (Imperial Plum)", ly: 0, pat: 0, prim: "#3B164A", dk: "#220B2B", acc: "#DCA93E", paper: "#FAF6FC", txt: "#FFFFFF", sub: "#F4DA9C", motto: false },
    { id: "cb_26", cat: "modern", label: "២៦. គម្របខ្មៅប្រណីត-មាស (Charcoal Gold)", ly: 0, pat: 3, prim: "#1E222A", dk: "#101318", acc: "#DBAA3E", paper: "#F7F8FA", txt: "#FFFFFF", sub: "#F4DA9C", motto: false },
    { id: "cb_27", cat: "modern", label: "២៧. គម្របក្រដាសស-ក្បាច់ថ្មបាយ័ន", ly: 1, pat: 7, prim: "#2B3540", dk: "#181E25", acc: "#C99A2E", paper: "#FFFFFF", txt: "#1E2630", sub: "#3E4C5C", motto: true },
    { id: "cb_28", cat: "modern", label: "២៨. គម្របស៊ុមហូលស្វាយផ្កាត្របែក", ly: 2, pat: 2, prim: "#4A1D5E", dk: "#2C0E39", acc: "#D4A43C", paper: "#FCF8FE", txt: "#3B164A", sub: "#622B7A", motto: false },
    { id: "cb_29", cat: "modern", label: "២៩. គម្របខ្លោងទ្វារផ្កាឈូកសូត្រ-មាស", ly: 4, pat: 4, prim: "#6E2242", dk: "#421226", acc: "#E2B555", paper: "#FDF6F9", txt: "#FFFFFF", sub: "#F7DFA8", motto: false },
    { id: "cb_30", cat: "modern", label: "៣០. គម្របពីរពណ៌ខៀវស្វាយទំនើប-មាស", ly: 5, pat: 1, prim: "#262052", dk: "#141030", acc: "#E0B245", paper: "#FAF9FD", txt: "#201A45", sub: "#41397A", motto: true },

    // 31-44: Authentic Kbach Ivory & Golden Angkor (Textures 1, 2, 3, 4)
    { id: "cb_31", cat: "kbach_ivory", label: "៣១. គម្របក្បាច់ភ្ញីពេជ្រមាស-សភ្លឺ (Diamond Ivory)", ly: 1, pat: 0, prim: "#6B4A1A", dk: "#422B0C", acc: "#C99A2E", paper: "#FFFFFF", txt: "#42280B", sub: "#7A541B", motto: true, tex: 1 },
    { id: "cb_32", cat: "kbach_ivory", label: "៣២. គម្របក្បាច់ភ្ញីពេជ្រមាស-ស៊ុមឈាមជ្រូក", ly: 2, pat: 0, prim: "#521520", dk: "#330B12", acc: "#D4A438", paper: "#FFFDFA", txt: "#4A141D", sub: "#782432", motto: false, tex: 1 },
    { id: "cb_33", cat: "kbach_ivory", label: "៣៣. គម្របក្បាច់ភ្ញីពេជ្រមាស-បដាខៀវរាជវង្ស", ly: 3, pat: 1, prim: "#123060", dk: "#091A38", acc: "#D8A73A", paper: "#FFFFFF", txt: "#102A54", sub: "#244C82", motto: false, tex: 1 },
    { id: "cb_34", cat: "kbach_ivory", label: "៣៤. គម្របក្បាច់ផ្កាចន្ទន៍សូត្រ-ភ្លុកសំរិទ្ធ (Phka Chan)", ly: 1, pat: 2, prim: "#5E3818", dk: "#3A200B", acc: "#C88E32", paper: "#FFFDF8", txt: "#45240C", sub: "#73441E", motto: true, tex: 2 },
    { id: "cb_35", cat: "kbach_ivory", label: "៣៥. គម្របក្បាច់ផ្កាចន្ទន៍-ពីរពណ៌ត្នោតមាស", ly: 5, pat: 2, prim: "#472614", dk: "#2B150A", acc: "#D6A238", paper: "#FFFDF7", txt: "#3F2010", sub: "#6E3E22", motto: true, tex: 2 },
    { id: "cb_36", cat: "kbach_ivory", label: "៣៦. គម្របក្បាច់ផ្កាចន្ទន៍-ស៊ុមបៃតងមរកត", ly: 2, pat: 5, prim: "#104430", dk: "#08281B", acc: "#D4A43A", paper: "#FCFDFB", txt: "#0E3B29", sub: "#1F6146", motto: false, tex: 2 },
    { id: "cb_37", cat: "kbach_ivory", label: "៣៧. គម្របក្បាច់ផ្កាឈូកភ្លុក-រាជសារ (Ivory Lotus)", ly: 1, pat: 6, prim: "#6A4E1E", dk: "#422F0E", acc: "#C99C3C", paper: "#FFFCF5", txt: "#48320D", sub: "#7A5920", motto: true, tex: 3 },
    { id: "cb_38", cat: "kbach_ivory", label: "៣៨. គម្របក្បាច់ផ្កាឈូកភ្លុក-ស៊ុមខៀវកណ្តៀង", ly: 2, pat: 4, prim: "#143A6E", dk: "#0A2040", acc: "#D8A83A", paper: "#FFFDF9", txt: "#102A54", sub: "#26528C", motto: false, tex: 3 },
    { id: "cb_39", cat: "kbach_ivory", label: "៣៩. គម្របក្បាច់ផ្កាឈូកភ្លុក-ពីរពណ៌ឈាមជ្រូក", ly: 5, pat: 7, prim: "#581724", dk: "#350B14", acc: "#DFB042", paper: "#FFFCF7", txt: "#4A141E", sub: "#7A2738", motto: true, tex: 3 },
    { id: "cb_40", cat: "kbach_ivory", label: "៤០. គម្របក្បាច់អង្គរមាសសុទ្ធ (Angkor Gold)", ly: 1, pat: 3, prim: "#7A4C0E", dk: "#4C2D06", acc: "#E2A626", paper: "#FFFCF2", txt: "#523107", sub: "#855312", motto: true, tex: 4 },
    { id: "cb_41", cat: "kbach_ivory", label: "៤១. គម្របក្បាច់អង្គរមាស-ខ្លោងទ្វារប្រាសាទ", ly: 4, pat: 3, prim: "#56350A", dk: "#331E04", acc: "#E8B432", paper: "#FFFBF0", txt: "#FFFFFF", sub: "#FAE096", motto: false, tex: 4 },
    { id: "cb_42", cat: "kbach_ivory", label: "៤២. គម្របក្បាច់អង្គរមាស-ស៊ុមឈាមជ្រូក", ly: 2, pat: 0, prim: "#5A161E", dk: "#360A10", acc: "#E0A830", paper: "#FFFDF6", txt: "#4E1218", sub: "#7D2630", motto: false, tex: 4 },
    { id: "cb_43", cat: "kbach_ivory", label: "៤៣. គម្របក្បាច់អង្គរមាស-បដាឆ្វេងសំរិទ្ធ", ly: 3, pat: 1, prim: "#5C380E", dk: "#382006", acc: "#E2AA2E", paper: "#FFFCF4", txt: "#4A2B08", sub: "#7A4B16", motto: false, tex: 4 },
    { id: "cb_44", cat: "kbach_ivory", label: "៤៤. គម្របក្បាច់អង្គរមាស-ពីរពណ៌បៃតងប្រាសាទ", ly: 5, pat: 5, prim: "#164732", dk: "#0B2B1D", acc: "#DFA832", paper: "#FCFDF8", txt: "#123B29", sub: "#256348", motto: true, tex: 4 },

    // 45-58: Authentic Temple Pillar & Vermilion Phka Chan Brocade (Textures 5, 6)
    { id: "cb_45", cat: "kbach_royal", label: "៤៥. គម្របក្បាច់សសរវត្តខ្មែរ-ឈាមជ្រូកមាស (Pillar Maroon)", ly: 0, pat: 6, prim: "#4A1014", dk: "#2B0709", acc: "#DDA63A", paper: "#FCF7F0", txt: "#FFFFFF", sub: "#F5D996", motto: false, tex: 5 },
    { id: "cb_46", cat: "kbach_royal", label: "៤៦. គម្របក្បាច់សសរវត្តខ្មែរ-ខ្លោងទ្វារមាស", ly: 4, pat: 3, prim: "#541218", dk: "#32080C", acc: "#E2AE40", paper: "#FDF8F2", txt: "#FFFFFF", sub: "#F7DF9E", motto: false, tex: 5 },
    { id: "cb_47", cat: "kbach_royal", label: "៤៧. គម្របក្បាច់សសរវត្តខ្មែរ-ភ្លុករាជសារ", ly: 1, pat: 6, prim: "#5A161C", dk: "#360A0E", acc: "#D4A036", paper: "#FFFDF8", txt: "#4A1217", sub: "#7A242D", motto: true, tex: 5 },
    { id: "cb_48", cat: "kbach_royal", label: "៤៨. គម្របក្បាច់សសរវត្តខ្មែរ-ស៊ុមហូលភ្លុក", ly: 2, pat: 1, prim: "#4D1116", dk: "#2E080B", acc: "#DDA83C", paper: "#FFFDF9", txt: "#471015", sub: "#76222B", motto: false, tex: 5 },
    { id: "cb_49", cat: "kbach_royal", label: "៤៩. គម្របក្បាច់សសរវត្តខ្មែរ-បដាឆ្វេងមាស", ly: 3, pat: 7, prim: "#4A1014", dk: "#2B0709", acc: "#DFA93E", paper: "#FDF9F4", txt: "#451014", sub: "#75222A", motto: false, tex: 5 },
    { id: "cb_50", cat: "kbach_royal", label: "៥០. គម្របក្បាច់សសរវត្តខ្មែរ-ពីរពណ៌មាស", ly: 5, pat: 0, prim: "#521218", dk: "#30080C", acc: "#E0AA3E", paper: "#FFFBF6", txt: "#481016", sub: "#78232C", motto: true, tex: 5 },
    { id: "cb_51", cat: "kbach_royal", label: "៥១. គម្របក្បាច់សសរវត្ត-ខៀវរាជ្យប្រណីត", ly: 0, pat: 3, prim: "#162452", dk: "#0B1330", acc: "#E0AE42", paper: "#F7F9FD", txt: "#FFFFFF", sub: "#F5DD9C", motto: false, tex: 5 },
    { id: "cb_52", cat: "kbach_royal", label: "៥២. គម្របក្បាច់ផ្កាចន្ទន៍ក្រហមមាស (Vermilion Gold)", ly: 0, pat: 2, prim: "#7A2410", dk: "#4A1307", acc: "#EAB63E", paper: "#FEF8F2", txt: "#FFFFFF", sub: "#FAE29E", motto: false, tex: 6 },
    { id: "cb_53", cat: "kbach_royal", label: "៥៣. គម្របក្បាច់ផ្កាចន្ទន៍ក្រហម-ខ្លោងទ្វារអង្គរ", ly: 4, pat: 0, prim: "#6E1B12", dk: "#420D08", acc: "#ECB944", paper: "#FEF8F1", txt: "#FFFFFF", sub: "#FBE4A2", motto: false, tex: 6 },
    { id: "cb_54", cat: "kbach_royal", label: "៥៤. គម្របក្បាច់ផ្កាចន្ទន៍ក្រហម-ក្រដាសភ្លុក", ly: 1, pat: 2, prim: "#7A2612", dk: "#4D1508", acc: "#DC9E2E", paper: "#FFFDF7", txt: "#5E1C0C", sub: "#8F351E", motto: true, tex: 6 },
    { id: "cb_55", cat: "kbach_royal", label: "៥៥. គម្របក្បាច់ផ្កាចន្ទន៍ក្រហម-ស៊ុមមាសភ្លុក", ly: 2, pat: 1, prim: "#732010", dk: "#461106", acc: "#E6B03A", paper: "#FFFDF8", txt: "#59180B", sub: "#88301C", motto: false, tex: 6 },
    { id: "cb_56", cat: "kbach_royal", label: "៥៦. គម្របក្បាច់ផ្កាចន្ទន៍ក្រហម-បដាសូត្រឆ្វេង", ly: 3, pat: 5, prim: "#702210", dk: "#441206", acc: "#E5B03C", paper: "#FEF9F4", txt: "#571A0C", sub: "#85311E", motto: false, tex: 6 },
    { id: "cb_57", cat: "kbach_royal", label: "៥៧. គម្របក្បាច់ផ្កាចន្ទន៍ក្រហម-ពីរពណ៌មាស", ly: 5, pat: 6, prim: "#752112", dk: "#481208", acc: "#E8B440", paper: "#FFFBF5", txt: "#5A190C", sub: "#8A3220", motto: true, tex: 6 },
    { id: "cb_58", cat: "kbach_royal", label: "៥៨. គម្របក្បាច់ផ្កាចន្ទន៍ទឹកក្រូចសូត្រ-មាស", ly: 0, pat: 3, prim: "#6B330C", dk: "#401C05", acc: "#EDBC46", paper: "#FEF9F0", txt: "#FFFFFF", sub: "#FCE5A4", motto: false, tex: 6 },

    // 59-70: Authentic Royal Palace Plum & Gold Trellis Brocade (Textures 7, 8)
    { id: "cb_59", cat: "kbach_palace", label: "៥៩. គម្របក្បាច់ភ្ញីអង្គរស្វាយមាស (Royal Plum Gold)", ly: 0, pat: 6, prim: "#3A163E", dk: "#200A23", acc: "#E2AE42", paper: "#FAF6FC", txt: "#FFFFFF", sub: "#F7DFA0", motto: false, tex: 7 },
    { id: "cb_60", cat: "kbach_palace", label: "៦០. គម្របក្បាច់ភ្ញីអង្គរស្វាយ-ខ្លោងទ្វារមាស", ly: 4, pat: 3, prim: "#331242", dk: "#1C0826", acc: "#E6B448", paper: "#FAF6FD", txt: "#FFFFFF", sub: "#F8E2A6", motto: false, tex: 7 },
    { id: "cb_61", cat: "kbach_palace", label: "៦១. គម្របក្បាច់ភ្ញីអង្គរស្វាយ-ភ្លុករាជសារ", ly: 1, pat: 6, prim: "#461A4C", dk: "#290D2E", acc: "#D4A238", paper: "#FDFBFE", txt: "#38143D", sub: "#632A6B", motto: true, tex: 7 },
    { id: "cb_62", cat: "kbach_palace", label: "៦២. គម្របក្បាច់ភ្ញីអង្គរស្វាយ-ស៊ុមហូលមាស", ly: 2, pat: 5, prim: "#3D1742", dk: "#230B26", acc: "#DFAC42", paper: "#FEFCFF", txt: "#38143D", sub: "#612869", motto: false, tex: 7 },
    { id: "cb_63", cat: "kbach_palace", label: "៦៣. គម្របក្បាច់ភ្ញីអង្គរស្វាយ-បដាឆ្វេង", ly: 3, pat: 1, prim: "#3A163E", dk: "#210A24", acc: "#E0AE44", paper: "#FBF8FD", txt: "#36133A", sub: "#5E2766", motto: false, tex: 7 },
    { id: "cb_64", cat: "kbach_palace", label: "៦៤. គម្របក្បាច់ភ្ញីអង្គរស្វាយ-ពីរពណ៌មាស", ly: 5, pat: 7, prim: "#3E1846", dk: "#230B29", acc: "#E4B246", paper: "#FCF9FE", txt: "#38143D", sub: "#632B6C", motto: true, tex: 7 },
    { id: "cb_65", cat: "kbach_palace", label: "៦៥. គម្របក្បាច់ស៊ុមមាសព្រះបរមរាជវាំង (Palace Trellis)", ly: 0, pat: 7, prim: "#381436", dk: "#1F091E", acc: "#E5B242", paper: "#FAF6FB", txt: "#FFFFFF", sub: "#F9E2A2", motto: false, tex: 8 },
    { id: "cb_66", cat: "kbach_palace", label: "៦៦. គម្របក្បាច់ស៊ុមមាសរាជវាំង-ខ្លោងទ្វារអង្គរ", ly: 4, pat: 6, prim: "#441634", dk: "#260A1D", acc: "#E8B648", paper: "#FCF7FA", txt: "#FFFFFF", sub: "#FAE5A8", motto: false, tex: 8 },
    { id: "cb_67", cat: "kbach_palace", label: "៦៧. គម្របក្បាច់ស៊ុមមាសរាជវាំង-ភ្លុកប្រណីត", ly: 1, pat: 3, prim: "#481B3E", dk: "#290E23", acc: "#D8A438", paper: "#FFFDFE", txt: "#3A1432", sub: "#692A5B", motto: true, tex: 8 },
    { id: "cb_68", cat: "kbach_palace", label: "៦៨. គម្របក្បាច់ស៊ុមមាសរាជវាំង-ស៊ុមភ្លុកមាស", ly: 2, pat: 0, prim: "#3C1538", dk: "#220A20", acc: "#E2B042", paper: "#FFFDFE", txt: "#381334", sub: "#66275F", motto: false, tex: 8 },
    { id: "cb_69", cat: "kbach_palace", label: "៦៩. គម្របក្បាច់ស៊ុមមាសរាជវាំង-បដាឆ្វេងរាជ្យ", ly: 3, pat: 2, prim: "#3A1436", dk: "#20091E", acc: "#E4B244", paper: "#FBF7FC", txt: "#361232", sub: "#62265B", motto: false, tex: 8 },
    { id: "cb_70", cat: "kbach_palace", label: "៧០. គម្របក្បាច់ស៊ុមមាសមហានគរ-ពីរពណ៌", ly: 5, pat: 6, prim: "#361A12", dk: "#1E0D08", acc: "#E8BA44", paper: "#FCF8F1", txt: "#361A12", sub: "#6B3B28", motto: true, tex: 8 },

    // 71-73: Official UME Master's Thesis Covers (Page 1, Page 2, and 1-Click Both Pages!)
    { id: "cb_73", cat: "ume_thesis", label: "★ គម្របសារណា UME អនុបណ្ឌិត ២ ទំព័រ (Page 1 ខៀវ + Page 2 ស)", ly: 8, pat: 0, prim: "#2B328C", dk: "#00B8F4", acc: "#F5E614", paper: "#FFFFFF", txt: "#FFFFFF", sub: "#B30000", motto: true },
    { id: "cb_71", cat: "ume_thesis", label: "៧១. គម្របក្រៅ UME អនុបណ្ឌិត ទំព័រទី ១ (Page 1) — ខៀវរាជវង្ស-ផ្ទៃមេឃកោង", ly: 6, pat: 0, prim: "#2B328C", dk: "#00B8F4", acc: "#F5E614", paper: "#F7C69E", txt: "#FFFFFF", sub: "#1A237E", motto: true },
    { id: "cb_72", cat: "ume_thesis", label: "៧២. គម្របក្នុង UME អនុបណ្ឌិត ទំព័រទី ២ (Page 2) — ផ្ទៃស-ប្រអប់ក្រហមផ្លូវការ", ly: 7, pat: 0, prim: "#2B328C", dk: "#B30000", acc: "#E01B24", paper: "#FFFFFF", txt: "#2B328C", sub: "#1E293B", motto: true },

    // 74-76: Official UME Bachelor's Degree Covers (Burnt Brown #993400 + Cyan #00CCFF + Peach #FFCB99 Page 1 & White Formal Page 2!)
    { id: "cb_76", cat: "ume_thesis", label: "★ គម្របសារណា UME បរិញ្ញាបត្រ ២ ទំព័រ (Bachelor: Page 1 ត្នោត + Page 2 ស)", ly: 11, pat: 0, prim: "#993400", dk: "#00CCFF", acc: "#F9FF05", paper: "#FFFFFF", txt: "#FFFFFF", sub: "#C00000", motto: true },
    { id: "cb_74", cat: "ume_thesis", label: "៧៤. គម្របក្រៅ UME បរិញ្ញាបត្រ ទំព័រទី ១ (Bachelor Page 1) — ត្នោត-ផ្ទៃមេឃកោង", ly: 9, pat: 0, prim: "#993400", dk: "#00CCFF", acc: "#F9FF05", paper: "#FFCB99", txt: "#FFFFFF", sub: "#0E1A80", motto: true },
    { id: "cb_75", cat: "ume_thesis", label: "៧៥. គម្របក្នុង UME បរិញ្ញាបត្រ ទំព័រទី ២ (Bachelor Page 2) — ផ្ទៃស-ប្រអប់ក្រហម", ly: 10, pat: 0, prim: "#1E2278", dk: "#C00000", acc: "#E90B0A", paper: "#FFFFFF", txt: "#1E2278", sub: "#1E293B", motto: true }
  ];

  const SLIDE_BY_ID = Object.create(null);
  const COMP_PALETTE = ["#1E6B52", "#1D5B8C", "#8F4818", "#6A2E7A", "#246E78", "#2B7A3B", "#B82B2B", "#7A4B14", "#145E7A"];
  const HEADER_FONTS = ["Khmer OS Muol Light", "Khmer OS Muol", "Khmer OS Kangrey", "Khmer OS Bokor", "Khmer OS Metal Chrieng", "Khmer OS Moulpali"];
  const BODY_FONTS = ["Khmer OS Siemreap", "Khmer OS Battambang", "Khmer OS Content", "Khmer OS", "Khmer OS System"];
  SLIDE_THEMES.forEach((s, idx) => {
    s.idx = idx;
    s.acc2 = COMP_PALETTE[(idx + 1) % COMP_PALETTE.length];
    s.hs = idx % 8;
    s.ss = (idx * 5 + 1) % 6;
    s.ip = (idx * 3) % 7;
    s.hFont = HEADER_FONTS[idx % HEADER_FONTS.length];
    s.bFont = BODY_FONTS[(idx * 2 + 1) % BODY_FONTS.length];
    s.pal5 = [
      s.dk2.replace("#", ""),
      s.dk.replace("#", ""),
      s.acc.replace("#", ""),
      s.acc2.replace("#", ""),
      COMP_PALETTE[(idx * 3 + 2) % COMP_PALETTE.length].replace("#", "")
    ];
    SLIDE_BY_ID[s.id] = s;
  });
  const COVER_BY_ID = Object.create(null);
  COVER_BOOKS.forEach(c => { COVER_BY_ID[c.id] = c; });

  function hexToRgb(hex) {
    const h = hex.replace("#", "");
    return [parseInt(h.slice(0, 2), 16), parseInt(h.slice(2, 4), 16), parseInt(h.slice(4, 6), 16)];
  }
  function rgba(hex, a) {
    const [r, g, b] = hexToRgb(hex);
    return `rgba(${r},${g},${b},${a})`;
  }
  function mixHex(h1, h2, t) {
    const [r1, g1, b1] = hexToRgb(h1);
    const [r2, g2, b2] = hexToRgb(h2);
    const ch = (v) => Math.max(0, Math.min(255, Math.round(v))).toString(16).padStart(2, "0");
    return "#" + ch(r1 + (r2 - r1) * t) + ch(g1 + (g2 - g1) * t) + ch(b1 + (b2 - b1) * t);
  }
  function escXml(s) {
    return String(s || "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  }

  function dataUrlToBytes(dataUrl) {
    const b64 = dataUrl.split(",")[1];
    const bin = atob(b64);
    const out = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
    return out;
  }

  function drawHolTile(ctx, cx, cy, cell, pat, colMain, colSoft) {
    const r = cell * 0.40;
    ctx.strokeStyle = colSoft;
    ctx.lineWidth = 1.1;
    if (pat === 0 || pat === 2) {
      ctx.beginPath();
      ctx.moveTo(cx, cy - cell * 0.5); ctx.lineTo(cx + cell * 0.5, cy);
      ctx.lineTo(cx, cy + cell * 0.5); ctx.lineTo(cx - cell * 0.5, cy); ctx.closePath();
      ctx.stroke();
      ctx.strokeStyle = colMain;
      ctx.lineWidth = 1.5;
      const petals = pat === 0 ? 8 : 4;
      for (let i = 0; i < petals; i++) {
        const ang = i * (Math.PI * 2 / petals);
        const px = cx + Math.cos(ang) * r * 0.52;
        const py = cy + Math.sin(ang) * r * 0.52;
        ctx.beginPath(); ctx.arc(px, py, r * 0.28, 0, Math.PI * 2); ctx.stroke();
      }
      ctx.beginPath(); ctx.arc(cx, cy, r * 0.24, 0, Math.PI * 2); ctx.stroke();
    } else if (pat === 1 || pat === 7) {
      for (let layer = 1; layer <= 3; layer++) {
        const d = cell * (0.14 * layer);
        ctx.strokeStyle = layer === 2 ? colMain : colSoft;
        ctx.beginPath();
        ctx.moveTo(cx, cy - d); ctx.lineTo(cx + d, cy);
        ctx.lineTo(cx, cy + d); ctx.lineTo(cx - d, cy); ctx.closePath(); ctx.stroke();
      }
    } else if (pat === 3 || pat === 6) {
      const d1 = cell * 0.44, d2 = cell * 0.22;
      ctx.beginPath();
      ctx.moveTo(cx - d2, cy - d1); ctx.lineTo(cx + d2, cy - d1);
      ctx.lineTo(cx + d1, cy - d2); ctx.lineTo(cx + d1, cy + d2);
      ctx.lineTo(cx + d2, cy + d1); ctx.lineTo(cx - d2, cy + d1);
      ctx.lineTo(cx - d1, cy + d2); ctx.lineTo(cx - d1, cy - d2); ctx.closePath(); ctx.stroke();
      ctx.strokeStyle = colMain;
      ctx.beginPath();
      ctx.moveTo(cx, cy - d2); ctx.lineTo(cx + d2, cy);
      ctx.lineTo(cx, cy + d2); ctx.lineTo(cx - d2, cy); ctx.closePath(); ctx.stroke();
    } else if (pat === 4) {
      ctx.strokeStyle = colMain;
      ctx.beginPath(); ctx.arc(cx, cy + cell * 0.05, cell * 0.48, Math.PI, 0); ctx.stroke();
      ctx.strokeStyle = colSoft;
      ctx.beginPath(); ctx.arc(cx, cy + cell * 0.10, cell * 0.32, Math.PI, 0); ctx.stroke();
    } else {
      ctx.strokeStyle = colMain;
      ctx.beginPath();
      ctx.moveTo(cx - r, cy + r * 0.4);
      ctx.bezierCurveTo(cx - r * 0.3, cy - r * 0.9, cx + r * 0.3, cy + r * 0.9, cx + r, cy - r * 0.4);
      ctx.stroke();
      ctx.strokeStyle = colSoft;
      ctx.beginPath(); ctx.arc(cx, cy, r * 0.2, 0, Math.PI * 2); ctx.stroke();
    }
  }

  function paintKbachTextureBackground(ctx, w, h, bg1, bg2, texId, isDark, isCoverPage) {
    const img = global.VthoeurnKbachTextures && global.VthoeurnKbachTextures.getTextureImage(texId);
    if (!img) {
      paintHolBackground(ctx, w, h, bg1, bg2, mixHex(bg1, "#D4A02E", 0.4), 0, isDark);
      return;
    }

    const grad = ctx.createLinearGradient(0, 0, w, h);
    grad.addColorStop(0, bg1);
    grad.addColorStop(1, bg2);
    ctx.fillStyle = grad;
    ctx.fillRect(0, 0, w, h);

    const isLightTile = (texId >= 1 && texId <= 4);
    const tileSz = isCoverPage ? 330 : 280;
    let alpha;
    if (isDark) {
      alpha = isLightTile ? (isCoverPage ? 0.22 : 0.18) : (isCoverPage ? 0.84 : 0.78);
    } else {
      alpha = isLightTile ? (isCoverPage ? 0.72 : 0.24) : (isCoverPage ? 0.16 : 0.11);
    }

    ctx.save();
    ctx.globalAlpha = alpha;
    for (let y = 0; y < h; y += tileSz) {
      for (let x = 0; x < w; x += tileSz) {
        ctx.drawImage(img, x, y, tileSz, tileSz);
      }
    }
    ctx.restore();

    if (isDark && !isLightTile) {
      const veilA = isCoverPage ? 0.37 : 0.42;
      const vg = ctx.createLinearGradient(0, 0, w, h);
      vg.addColorStop(0, rgba(bg1, veilA));
      vg.addColorStop(1, rgba(bg2, veilA + 0.11));
      ctx.fillStyle = vg;
      ctx.fillRect(0, 0, w, h);
    } else if (!isDark && isCoverPage && isLightTile) {
      const rg = ctx.createRadialGradient(w * 0.5, h * 0.5, 40, w * 0.5, h * 0.5, Math.max(w, h) * 0.52);
      rg.addColorStop(0, rgba(bg1, 0.56));
      rg.addColorStop(1, rgba(bg1, 0.08));
      ctx.fillStyle = rg;
      ctx.fillRect(0, 0, w, h);
    }
  }

  function paintHolBackground(ctx, w, h, bg1, bg2, motifHex, pat, isDark) {
    const grad = ctx.createLinearGradient(0, 0, w, h);
    grad.addColorStop(0, bg1);
    grad.addColorStop(1, bg2);
    ctx.fillStyle = grad;
    ctx.fillRect(0, 0, w, h);

    const rg = ctx.createRadialGradient(w * 0.5, h * 0.45, 20, w * 0.5, h * 0.5, Math.max(w, h) * 0.72);
    rg.addColorStop(0, isDark ? rgba(mixHex(bg1, "#FFFFFF", 0.25), 0.16) : "rgba(255,255,255,0.22)");
    rg.addColorStop(1, "rgba(0,0,0,0)");
    ctx.fillStyle = rg;
    ctx.fillRect(0, 0, w, h);

    ctx.strokeStyle = rgba(motifHex, isDark ? 0.05 : 0.04);
    ctx.lineWidth = 1;
    for (let y = 0; y < h; y += 6) {
      ctx.beginPath(); ctx.moveTo(0, y); ctx.lineTo(w, y); ctx.stroke();
    }

    const cell = Math.max(64, Math.min(w, h) / 9.5);
    const colMain = rgba(motifHex, isDark ? 0.11 : 0.10);
    const colSoft = rgba(motifHex, isDark ? 0.07 : 0.06);
    const cols = Math.ceil(w / cell) + 2;
    const rows = Math.ceil(h / cell) + 2;
    for (let r = -1; r < rows; r++) {
      const offX = (r % 2 === 0) ? 0 : cell * 0.5;
      for (let c = -1; c < cols; c++) {
        drawHolTile(ctx, c * cell + offX, r * cell, cell, pat, colMain, colSoft);
      }
    }
  }

  function drawKbachCorner(ctx, x, y, size, idx, gold, darkGold) {
    ctx.save();
    ctx.translate(x, y);
    ctx.rotate(idx * Math.PI / 2);
    ctx.strokeStyle = gold; ctx.lineWidth = 2.5;
    ctx.beginPath(); ctx.moveTo(0, size); ctx.lineTo(0, 0); ctx.lineTo(size, 0); ctx.stroke();
    ctx.strokeStyle = rgba(darkGold, 0.75); ctx.lineWidth = 1.3;
    ctx.beginPath(); ctx.moveTo(8, size * 0.8); ctx.lineTo(8, 8); ctx.lineTo(size * 0.8, 8); ctx.stroke();
    ctx.fillStyle = rgba(gold, 0.85);
    ctx.beginPath();
    ctx.moveTo(4, 4);
    ctx.bezierCurveTo(size * 0.25, 4, size * 0.36, size * 0.14, size * 0.42, size * 0.05);
    ctx.bezierCurveTo(size * 0.25, size * 0.25, size * 0.25, size * 0.25, size * 0.05, size * 0.42);
    ctx.bezierCurveTo(size * 0.14, size * 0.36, 4, size * 0.25, 4, 4);
    ctx.fill();
    ctx.restore();
  }

  function renderSlideBgJpegBytes(spec, isCover) {
    const w = 1280, h = 720;
    const canvas = document.createElement("canvas");
    canvas.width = w; canvas.height = h;
    const ctx = canvas.getContext("2d");

    if (isCover) {
      if (spec.tex > 0) paintKbachTextureBackground(ctx, w, h, spec.dk, spec.dk2, spec.tex, true, true);
      else paintHolBackground(ctx, w, h, spec.dk, spec.dk2, mixHex(spec.dk, spec.acc, 0.50), spec.pat, true);
    } else {
      if (spec.tex > 0) paintKbachTextureBackground(ctx, w, h, spec.lt, mixHex(spec.lt, spec.acc, 0.06), spec.tex, false, false);
      else paintHolBackground(ctx, w, h, spec.lt, mixHex(spec.lt, spec.acc, 0.06), mixHex(spec.dk, spec.acc, 0.38), spec.pat, false);
    }

    return dataUrlToBytes(canvas.toDataURL("image/jpeg", 0.88));
  }

  // Helper to emit individual clickable/editable/deletable DrawingML shapes (EMU: 1pt = 12700)
  function ptE(pt) { return Math.round(pt * 12700); }
  function ptPosE(pt) { return Math.max(1, Math.round(pt * 12700)); }
  function pSp(id, name, prst, x, y, w, h, fillHex, alphaPct, lineHex, linePt, textOpt) {
    const fillXml = fillHex
      ? `<a:solidFill><a:srgbClr val="${fillHex.replace("#", "")}">${(alphaPct && alphaPct > 0 && alphaPct < 100) ? `<a:alpha val="${Math.round(alphaPct * 1000)}"/>` : ""}</a:srgbClr></a:solidFill>`
      : `<a:noFill/>`;
    const lnXml = lineHex
      ? `<a:ln w="${ptPosE(linePt || 1.2)}"><a:solidFill><a:srgbClr val="${lineHex.replace("#", "")}"/></a:solidFill></a:ln>`
      : `<a:ln><a:noFill/></a:ln>`;
    const txt = textOpt ? textOpt.text || "" : "";
    const fName = (textOpt && textOpt.font) || "Khmer OS Siemreap";
    const fSz = Math.max(600, Math.round(((textOpt && textOpt.sz) || 14) * 100));
    const fCol = ((textOpt && textOpt.color) || "222222").replace("#", "");
    const algn = (textOpt && textOpt.align) || "l";
    const txBody = textOpt
      ? `<p:txBody><a:bodyPr wrap="square" anchor="ctr" lIns="63500" tIns="38100" rIns="63500" bIns="38100"/><a:lstStyle/><a:p><a:pPr algn="${algn}"/><a:r><a:rPr lang="km-KH" sz="${fSz}"${textOpt.bold ? ' b="1"' : ''}><a:solidFill><a:srgbClr val="${fCol}"/></a:solidFill><a:latin typeface="${escXml(fName)}"/><a:cs typeface="${escXml(fName)}"/></a:rPr><a:t>${escXml(txt)}</a:t></a:r></a:p></p:txBody>`
      : `<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="km-KH"/></a:p></p:txBody>`;
    return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${escXml(name)}"/><p:cNvSpPr${textOpt && textOpt.isBox ? ' txBox="1"' : ""}/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${ptE(x)}" y="${ptE(y)}"/><a:ext cx="${ptPosE(w)}" cy="${ptPosE(h)}"/></a:xfrm><a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom>${fillXml}${lnXml}</p:spPr>${txBody}</p:sp>`;
  }

  function pLine(id, name, x1, y1, x2, y2, lineHex, linePt) {
    const x = Math.min(x1, x2), y = Math.min(y1, y2);
    const w = Math.abs(x2 - x1), h = Math.abs(y2 - y1);
    const fh = x2 < x1 ? ' flipH="1"' : "";
    const fv = y2 < y1 ? ' flipV="1"' : "";
    const col = (lineHex || "D4AF37").replace("#", "");
    return `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="${id}" name="${escXml(name)}"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr><a:xfrm${fh}${fv}><a:off x="${ptE(x)}" y="${ptE(y)}"/><a:ext cx="${ptE(w)}" cy="${ptE(h)}"/></a:xfrm><a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom><a:ln w="${ptE(linePt || 1.5)}"><a:solidFill><a:srgbClr val="${col}"/></a:solidFill></a:ln></p:spPr></p:cxnSp>`;
  }

  function pKbachCorners(nextId, sw, sh, topY, botY, sideM, size, acc, sec) {
    let out = "";
    const pts = [[sideM, topY, 1, 1], [sw - sideM, topY, -1, 1], [sw - sideM, botY, -1, -1], [sideM, botY, 1, -1]];
    pts.forEach(([cx, cy, sx, sy], i) => {
      out += pLine(nextId(), `KbachH_${i}`, cx, cy, cx + sx * size, cy, acc, 1.8);
      out += pLine(nextId(), `KbachV_${i}`, cx, cy, cx, cy + sy * size, acc, 1.8);
      out += pSp(nextId(), `KbachD_${i}`, "diamond", cx + (sx > 0 ? 4 : -13), cy + (sy > 0 ? 4 : -13), 9, 9, sec, 0, acc, 0.75, null);
    });
    return out;
  }

  const MAC_ICON_PACKS = [
    ["?", "\u25A4", "\u2696", "\u2726", "\u25CE", "\u2756", "\u2699", "\u2605", "\u2713", "\u279C"],
    ["\u25C6", "\u25CF", "\u25B2", "\u25A0", "\u2B22", "\u25C8", "\u25C9", "\u25B6", "\u25C7", "\u2726"],
    ["\u2460", "\u2461", "\u2462", "\u2463", "\u2464", "\u2465", "\u2466", "\u2467", "\u2468", "\u2469"],
    ["\u17E1", "\u17E2", "\u17E3", "\u17E4", "\u17E5", "\u17E6", "\u17E7", "\u17E8", "\u17E9", "\u17E0"],
    ["\u2654", "\u2655", "\u269C", "\u2727", "\u273F", "\u2740", "\u272A", "\u2742", "\u273A", "\u2723"],
    ["\u26A1", "\u2699", "\u229E", "\u2B21", "\u25A3", "\u25B3", "\u25BD", "\u25E9", "\u25E7", "\u25B6"],
    ["\u2794", "\u27A4", "\u27A5", "\u27F3", "\u2713", "\u2714", "\u2726", "\u2756", "\u2605", "\u2666"]
  ];
  const CARD_PRSTS = ["roundRect", "rect", "snip1Rect", "snip2SameRect", "plaque", "round2DiagRect"];
  const NODE_PRSTS = ["ellipse", "octagon", "hexagon", "diamond", "plaque", "round2DiagRect"];

  function pHeaderShapes(nextId, spec, sw, sh, dk, dk2, acc, accSoft, acc2, titleLt, headFont) {
    let out = "";
    const hs = (spec.hs || 0) % 8;
    if (hs === 0) {
      out += pSp(nextId(), "CornerArc1", "ellipse", sw * 0.83, -sh * 0.16, sw * 0.24, sw * 0.24, acc, 12, null, 0, null);
      out += pSp(nextId(), "CornerArc2", "ellipse", -sw * 0.08, sh * 0.75, sw * 0.21, sw * 0.21, acc, 10, null, 0, null);
      out += pSp(nextId(), "HeaderBar", "rect", 0, 0, sw, 52, dk2, 0, null, 0, null);
      out += pSp(nextId(), "GoldTrim", "rect", 0, 52, sw, 3.5, acc, 0, null, 0, null);
      out += pSp(nextId(), "EmblemRingL", "ellipse", 16, 4, 44, 44, "FFFFFF", 92, acc, 1.4, null);
      out += pSp(nextId(), "EmblemRingR", "ellipse", sw - 60, 4, 44, 44, "FFFFFF", 92, acc, 1.4, null);
      out += pSp(nextId(), "FooterLine", "rect", 0, sh - 4, sw, 4, acc, 0, null, 0, null);
      out += pKbachCorners(nextId, sw, sh, 62, sh - 10, 12, 22, acc, acc);
      out += pSp(nextId(), "TitleAccentBar", "rect", 32, 68, 5, 38, acc, 0, null, 0, null);
    } else if (hs === 1) {
      out += pSp(nextId(), "HeaderBar", "roundRect", 28, 12, sw - 56, 44, dk2, 0, acc, 1.5, null);
      out += pSp(nextId(), "HdiaL", "diamond", 40, 22, 22, 22, acc, 0, "FFFFFF", 1, null);
      out += pSp(nextId(), "HdiaR", "diamond", sw - 62, 22, 22, 22, acc, 0, "FFFFFF", 1, null);
      out += pLine(nextId(), "FooterLine", 40, sh - 10, sw - 40, sh - 10, acc, 2.2);
      out += pSp(nextId(), "Fdia", "diamond", sw * 0.5 - 7, sh - 17, 14, 14, acc, 0, dk2, 1, null);
      out += pSp(nextId(), "TitleAccentBar", "rect", 34, 68, 6, 38, acc2, 0, null, 0, null);
    } else if (hs === 2) {
      out += pSp(nextId(), "SideBar", "rect", 0, 0, 26, sh, dk2, 0, null, 0, null);
      out += pSp(nextId(), "SideTrim", "rect", 26, 0, 4, sh, acc, 0, null, 0, null);
      out += pSp(nextId(), "HeaderBar", "rect", 30, 0, sw - 30, 48, dk, 90, null, 0, null);
      out += pLine(nextId(), "GoldTrim", 30, 48, sw, 48, acc, 2.5);
      out += pKbachCorners(nextId, sw, sh, 58, sh - 12, 38, 20, acc, acc2);
      out += pSp(nextId(), "HexH", "hexagon", sw - 54, 6, 36, 36, acc, 0, "FFFFFF", 1.2, null);
      out += pSp(nextId(), "TitleAccentBar", "rect", 42, 66, 5, 40, acc, 0, null, 0, null);
    } else if (hs === 3) {
      out += pSp(nextId(), "HeaderBar", "rect", 0, 0, sw * 0.68, 50, dk2, 0, null, 0, null);
      out += pSp(nextId(), "HeaderBar2", "rect", sw * 0.68, 0, sw * 0.32, 50, acc2, 0, null, 0, null);
      out += pSp(nextId(), "GoldTrim", "rect", 0, 50, sw, 4, acc, 0, null, 0, null);
      out += pLine(nextId(), "Ftr1", 18, sh - 12, sw - 18, sh - 12, acc, 1.8);
      out += pLine(nextId(), "Ftr2", 18, sh - 8, sw - 18, sh - 8, dk2, 1.2);
      out += pSp(nextId(), "TitleCap", "roundRect", 32, 64, sw - 64, 46, "FFFFFF", 75, acc, 1.1, null);
    } else if (hs === 4) {
      out += pLine(nextId(), "Bt", 14, 12, sw - 14, 12, acc, 2.2);
      out += pLine(nextId(), "Bb", 14, sh - 12, sw - 14, sh - 12, acc, 2.2);
      out += pLine(nextId(), "Bl", 14, 12, 14, sh - 12, acc, 2.2);
      out += pLine(nextId(), "Br", sw - 14, 12, sw - 14, sh - 12, acc, 2.2);
      out += pSp(nextId(), "HeaderBar", "snip2SameRect", sw * 0.16, 12, sw * 0.68, 38, dk2, 0, acc, 1.2, null);
      out += pKbachCorners(nextId, sw, sh, 20, sh - 20, 22, 24, acc, acc2);
      out += pSp(nextId(), "TitleAccentBar", "rect", 36, 66, 6, 38, dk2, 0, null, 0, null);
    } else if (hs === 5) {
      out += pSp(nextId(), "Trim1", "rect", 0, 0, sw, 8, dk2, 0, null, 0, null);
      out += pSp(nextId(), "Trim2", "rect", 0, 8, sw, 3, acc, 0, null, 0, null);
      out += pSp(nextId(), "HeaderBar", "chevron", 32, 18, 180, 36, dk2, 0, acc, 1.2, null);
      out += pLine(nextId(), "Udiv", 32, 112, sw - 32, 112, acc, 1.5);
      out += pSp(nextId(), "FooterLine", "rect", 0, sh - 6, sw, 6, dk2, 0, null, 0, null);
    } else if (hs === 6) {
      out += pSp(nextId(), "HeaderBar", "rect", 0, 0, sw, 48, dk2, 0, null, 0, null);
      out += pSp(nextId(), "ChevH1", "chevron", sw - 160, 6, 68, 36, acc, 0, null, 0, null);
      out += pSp(nextId(), "ChevH2", "chevron", sw - 102, 6, 68, 36, acc2, 0, null, 0, null);
      out += pKbachCorners(nextId, sw, sh, 56, sh - 12, 14, 24, acc, acc2);
      out += pSp(nextId(), "TitleAccentBar", "rect", 32, 66, 5, 38, acc, 0, null, 0, null);
      out += pSp(nextId(), "FooterLine", "rect", 0, sh - 5, sw, 5, acc, 0, null, 0, null);
    } else {
      out += pSp(nextId(), "HeaderBar", "rect", 0, 0, sw, 46, dk, 0, null, 0, null);
      out += pLine(nextId(), "GoldTrim", 0, 46, sw, 46, acc, 3);
      out += pSp(nextId(), "Med", "hexagon", sw - 68, 54, 46, 46, dk2, 0, acc, 1.6, null);
      out += pLine(nextId(), "Udiv", 36, 111, sw - 84, 111, acc2, 1.4);
      out += pSp(nextId(), "FooterLine", "rect", 0, sh - 5, sw, 5, dk2, 0, null, 0, null);
      out += pKbachCorners(nextId, sw, sh, 54, sh - 12, 14, 20, acc, acc2);
    }
    out += pSp(nextId(), "HdrBox", "rect", 70, 10, sw - 190, 32, null, 0, null, 0, { isBox: true, text: "", font: headFont, sz: 12.5, color: accSoft, align: "l" });
    out += pSp(nextId(), "TitleBox", "rect", 46, 63, sw - 120, 44, null, 0, null, 0, { isBox: true, text: "", font: headFont, sz: 20.5, color: titleLt, align: "l" });
    return out;
  }

  function pStyledTable(nextId, rows, cols, x, y, w, h, dk2, acc2, headFont, bodyFont) {
    const colW = ptE(w / cols);
    const rowH = ptE(h / rows);
    const gridCols = Array(cols).fill(`<a:gridCol w="${colW}"/>`).join("");
    let rowsXml = "";
    for (let r = 0; r < rows; r++) {
      const fc = r === 0 ? "FFFFFF" : "222222";
      const fn = r === 0 ? headFont : bodyFont;
      const sz = r === 0 ? 1350 : 1200;
      let cellsXml = "";
      for (let c = 0; c < cols; c++) {
        const bg = r === 0 ? (c === 0 ? acc2 : dk2) : (r % 2 === 1 ? "FFFFFF" : "F5F7FA");
        cellsXml += `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="km-KH" sz="${sz}"><a:solidFill><a:srgbClr val="${fc}"/></a:solidFill><a:latin typeface="${escXml(fn)}"/><a:cs typeface="${escXml(fn)}"/></a:rPr><a:t></a:t></a:r></a:p></a:txBody><a:tcPr><a:lnL w="12700"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:lnL><a:lnR w="12700"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:lnR><a:lnT w="12700"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:lnT><a:lnB w="12700"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:lnB><a:solidFill><a:srgbClr val="${bg}"/></a:solidFill></a:tcPr></a:tc>`;
      }
      rowsXml += `<a:tr h="${rowH}">${cellsXml}</a:tr>`;
    }
    return `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${nextId()}" name="Tbl${rows}x${cols}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="${ptE(x)}" y="${ptE(y)}"/><a:ext cx="${ptPosE(w)}" cy="${ptPosE(h)}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1" bandRow="1"/><a:tblGrid>${gridCols}</a:tblGrid>${rowsXml}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;
  }

  function buildKhmerSlideTemplatePptxBase64(spec, startPage, endPage) {
    const covJpg = renderSlideBgJpegBytes(spec, true);
    const cntJpg = renderSlideBgJpegBytes(spec, false);
    const sw = 960, sh = 540;

    const dk = spec.dk.replace("#", "");
    const dk2 = spec.dk2.replace("#", "");
    const acc = spec.acc.replace("#", "");
    const accSoft = spec.accSoft.replace("#", "");
    const acc2 = (spec.acc2 || spec.acc).replace("#", "");
    const titleLt = spec.titleLt.replace("#", "");
    const lt = spec.lt.replace("#", "");
    const headFont = spec.hFont || "Khmer OS Muol Light";
    const bodyFont = spec.bFont || "Khmer OS Siemreap";
    const altFont = "Khmer OS Battambang";
    const tIdx = spec.idx || 0;
    const cardPrst = CARD_PRSTS[(spec.ss || 0) % CARD_PRSTS.length];
    const nodePrst = NODE_PRSTS[(spec.ss || 0) % NODE_PRSTS.length];
    const pal = spec.pal5 || [dk2, dk, acc, acc2, "2B7A3B"];
    const pCol = (k) => pal[((k % pal.length) + pal.length) % pal.length];
    const glyph = (i) => {
      const pk = MAC_ICON_PACKS[(spec.ip || 0) % MAC_ICON_PACKS.length];
      return pk[((i % pk.length) + pk.length) % pk.length];
    };

    const totalPages = 46;
    const fromP = Math.max(1, startPage || 1);
    const toP = Math.min(totalPages, endPage || totalPages);
    const pageCount = toP - fromP + 1;

    let slideOverrides = "";
    let slideIdLst = "";
    let slideRelsXml = "";
    for (let sIdx = 1; sIdx <= pageCount; sIdx++) {
      slideOverrides += `  <Override PartName="/ppt/slides/slide${sIdx}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>\n`;
      slideIdLst += `<p:sldId id="${255 + sIdx}" r:id="rId${1 + sIdx}"/>`;
      slideRelsXml += `  <Relationship Id="rId${1 + sIdx}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${sIdx}.xml"/>\n`;
    }

    const contentTypes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="jpg" ContentType="image/jpeg"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
${slideOverrides}  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout3.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout4.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
</Types>`;

    const rootRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>`;

    const presXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
  <p:sldIdLst>${slideIdLst}</p:sldIdLst>
  <p:sldSz cx="12192000" cy="6858000" type="screen16x9"/>
  <p:notesSz cx="6858000" cy="9144000"/>
  <p:defaultTextStyle><a:defPPr/></p:defaultTextStyle>
</p:presentation>`;

    const presRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>
${slideRelsXml}</Relationships>`;

    const grpSpPrXml = `<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>`;

    const wrapSlide = (shapesXml, isCovBg, layoutIdx) => ({
      xml: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" showMasterSp="0">
  <p:cSld>
    <p:bg><p:bgPr><a:blipFill dpi="0" rotWithShape="1"><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></a:blipFill><a:effectLst/></p:bgPr></p:bg>
    <p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>${grpSpPrXml}${shapesXml}</p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>`,
      rels: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout${layoutIdx}.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${isCovBg ? "cover_hol.jpg" : "content_hol.jpg"}"/>
</Relationships>`
    });

    const pIcon = (nextId, name, cx, cy, d, fillHex, lineHex, gl, glyphHex) =>
      pSp(nextId(), name, nodePrst, cx - d * 0.5, cy - d * 0.5, d, d, fillHex, 0, lineHex, lineHex ? 1.4 : 0, {
        text: gl, font: "Segoe UI Symbol", sz: d * 0.42, color: glyphHex, align: "ctr", bold: true
      });

    const stride = 1 + ((tIdx * 3) % 41);
    const offset = (tIdx * 5) % 43;
    const slides = [];

    for (let page = fromP; page <= toP; page++) {
      let _id = 2;
      const nextId = () => _id++;
      let shXml = "";

      if (page === 1 || page === 2 || page === 46) {
        shXml += pSp(nextId(), "CoverArc1", "ellipse", sw * 0.66, -sh * 0.24, sw * 0.48, sw * 0.48, dk2, 65, null, 0, null);
        shXml += pSp(nextId(), "CoverArc2", "ellipse", -sw * 0.12, sh * 0.60, sw * 0.32, sw * 0.32, dk2, 65, null, 0, null);
        shXml += pLine(nextId(), "BorderTop", 18, 18, sw - 18, 18, acc, 2.5);
        shXml += pLine(nextId(), "BorderBot", 18, sh - 18, sw - 18, sh - 18, acc, 2.5);
        shXml += pLine(nextId(), "BorderLeft", 18, 18, 18, sh - 18, acc, 2.5);
        shXml += pLine(nextId(), "BorderRight", sw - 18, 18, sw - 18, sh - 18, acc, 2.5);
        shXml += pKbachCorners(nextId, sw, sh, 28, sh - 28, 28, 44, acc, accSoft);
        if (page === 1) {
          const covVar = tIdx % 4;
          if (covVar === 0) {
            shXml += pSp(nextId(), "EmblemFrameL", "ellipse", 44, 34, 118, 118, "FFFFFF", 92, acc, 2.2, null);
            shXml += pSp(nextId(), "EmblemFrameR", "ellipse", sw - 162, 34, 118, 118, "FFFFFF", 92, acc, 2.2, null);
            shXml += pLine(nextId(), "DividerL", sw * 0.28, sh * 0.44, sw * 0.48, sh * 0.44, acc, 2.2);
            shXml += pLine(nextId(), "DividerR", sw * 0.52, sh * 0.44, sw * 0.72, sh * 0.44, acc, 2.2);
            shXml += pSp(nextId(), "DividerDia", "diamond", sw * 0.50 - 8, sh * 0.44 - 8, 16, 16, acc, 0, accSoft, 1, null);
            shXml += pSp(nextId(), "MetaCard", cardPrst, sw * 0.06, sh * 0.715, sw * 0.88, sh * 0.205, dk2, 65, acc, 1.25, null);
            shXml += pSp(nextId(), "InstBox", "rect", sw * 0.19, 38, sw * 0.62, 110, null, 0, null, 0, { isBox: true, text: "", font: headFont, sz: 22, color: "FFFFFF", align: "ctr" });
            shXml += pSp(nextId(), "TitleBox", "rect", sw * 0.09, sh * 0.47, sw * 0.82, 112, null, 0, null, 0, { isBox: true, text: "", font: headFont, sz: 28, color: accSoft, align: "ctr" });
          } else if (covVar === 1) {
            shXml += pSp(nextId(), "EmblemC", nodePrst, sw * 0.5 - 54, 34, 108, 108, "FFFFFF", 92, acc, 2.4, null);
            shXml += pSp(nextId(), "Plaque", "roundRect", sw * 0.12, sh * 0.36, sw * 0.76, 156, dk2, 60, acc, 1.6, null);
            shXml += pSp(nextId(), "MetaCard", cardPrst, sw * 0.10, sh * 0.715, sw * 0.80, sh * 0.205, acc2, 75, acc, 1.25, null);
            shXml += pSp(nextId(), "InstBox", "rect", sw * 0.15, 152, sw * 0.70, 44, null, 0, null, 0, { isBox: true, text: "", font: headFont, sz: 18, color: accSoft, align: "ctr" });
            shXml += pSp(nextId(), "TitleBox", "rect", sw * 0.14, sh * 0.39, sw * 0.72, 130, null, 0, null, 0, { isBox: true, text: "", font: headFont, sz: 28, color: "FFFFFF", align: "ctr" });
          } else if (covVar === 2) {
            shXml += pSp(nextId(), "Lside", "rect", 36, 36, sw * 0.30, sh - 72, dk2, 75, acc, 1.5, null);
            shXml += pSp(nextId(), "EmblemL", nodePrst, 36 + sw * 0.15 - 56, 80, 112, 112, "FFFFFF", 92, acc, 2.2, null);
            shXml += pSp(nextId(), "MetaCard", cardPrst, sw * 0.37, sh * 0.68, sw * 0.57, sh * 0.22, dk2, 65, acc, 1.25, null);
            shXml += pSp(nextId(), "InstBox", "rect", 52, 220, sw * 0.26, 180, null, 0, null, 0, { isBox: true, text: "", font: headFont, sz: 19, color: accSoft, align: "ctr" });
            shXml += pSp(nextId(), "TitleBox", "rect", sw * 0.37, 110, sw * 0.57, 180, null, 0, null, 0, { isBox: true, text: "", font: headFont, sz: 29, color: "FFFFFF", align: "l" });
          } else {
            shXml += pSp(nextId(), "EmblemFrameL", "hexagon", 48, 42, 104, 104, "FFFFFF", 92, acc, 2, null);
            shXml += pSp(nextId(), "EmblemFrameR", "hexagon", sw - 152, 42, 104, 104, "FFFFFF", 92, acc, 2, null);
            shXml += pSp(nextId(), "Hero", cardPrst, sw * 0.08, sh * 0.34, sw * 0.84, 162, dk2, 62, acc, 1.8, null);
            shXml += pLine(nextId(), "DividerL", sw * 0.20, sh * 0.68, sw * 0.80, sh * 0.68, acc, 2);
            shXml += pSp(nextId(), "MetaCard", cardPrst, sw * 0.08, sh * 0.72, sw * 0.84, sh * 0.19, dk2, 70, acc2, 1.2, null);
            shXml += pSp(nextId(), "InstBox", "rect", sw * 0.19, 46, sw * 0.62, 100, null, 0, null, 0, { isBox: true, text: "", font: headFont, sz: 22, color: accSoft, align: "ctr" });
            shXml += pSp(nextId(), "TitleBox", "rect", sw * 0.11, sh * 0.37, sw * 0.78, 134, null, 0, null, 0, { isBox: true, text: "", font: headFont, sz: 28, color: "FFFFFF", align: "ctr" });
          }
          shXml += pSp(nextId(), "MetaBoxL", "rect", sw * 0.08, sh * 0.735, sw * 0.40, sh * 0.165, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 14, color: "FFFFFF", align: "l" });
          shXml += pSp(nextId(), "MetaBoxR", "rect", sw * 0.52, sh * 0.735, sw * 0.40, sh * 0.165, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 14, color: accSoft, align: "l" });
          slides.push(wrapSlide(shXml, true, 1));
        } else if (page === 2) {
          const sv = tIdx % 3;
          if (sv === 0) {
            shXml += pSp(nextId(), "SecRibbon", "rect", 68, sh * 0.24, 10, sh * 0.52, acc, 0, null, 0, null);
            shXml += pIcon(nextId, "SecIcon", 148, sh * 0.33, 54, acc, "FFFFFF", glyph(0), dk2);
            shXml += pSp(nextId(), "SecTitle", "rect", 190, sh * 0.26, sw - 260, 92, null, 0, null, 0, { isBox: true, text: "", font: headFont, sz: 30, color: "FFFFFF", align: "l" });
            shXml += pSp(nextId(), "SecSub", "rect", 190, sh * 0.46, sw - 260, 110, null, 0, null, 0, { isBox: true, text: "", font: altFont, sz: 17, color: accSoft, align: "l" });
          } else if (sv === 1) {
            shXml += pSp(nextId(), "SecCard", cardPrst, 96, sh * 0.22, sw - 192, sh * 0.56, dk2, 68, acc, 1.8, null);
            shXml += pIcon(nextId, "SecIcon", sw * 0.5, sh * 0.22, 62, acc, "FFFFFF", glyph(3), dk2);
            shXml += pSp(nextId(), "SecTitle", "rect", 130, sh * 0.33, sw - 260, 92, null, 0, null, 0, { isBox: true, text: "", font: headFont, sz: 30, color: "FFFFFF", align: "ctr" });
            shXml += pSp(nextId(), "SecSub", "rect", 130, sh * 0.52, sw - 260, 100, null, 0, null, 0, { isBox: true, text: "", font: altFont, sz: 17, color: accSoft, align: "ctr" });
          } else {
            shXml += pSp(nextId(), "SecChev", "chevron", 60, sh * 0.28, sw - 120, sh * 0.44, dk2, 72, acc, 1.6, null);
            shXml += pIcon(nextId, "SecIcon", 150, sh * 0.50, 60, acc, "FFFFFF", glyph(5), dk2);
            shXml += pSp(nextId(), "SecTitle", "rect", 210, sh * 0.34, sw - 330, 84, null, 0, null, 0, { isBox: true, text: "", font: headFont, sz: 29, color: "FFFFFF", align: "l" });
            shXml += pSp(nextId(), "SecSub", "rect", 210, sh * 0.52, sw - 330, 90, null, 0, null, 0, { isBox: true, text: "", font: altFont, sz: 16, color: accSoft, align: "l" });
          }
          slides.push(wrapSlide(shXml, true, 3));
        } else {
          shXml += pIcon(nextId, "EndIcon", sw * 0.5, sh * 0.27, 88, acc, "FFFFFF", glyph(7), dk2);
          shXml += pLine(nextId(), "EndDiv", sw * 0.24, sh * 0.54, sw * 0.76, sh * 0.54, acc, 2.2);
          shXml += pSp(nextId(), "EndCard", cardPrst, sw * 0.16, sh * 0.58, sw * 0.68, 96, dk2, 70, acc, 1.2, null);
          shXml += pSp(nextId(), "EndTitle", "rect", sw * 0.14, sh * 0.39, sw * 0.72, 70, null, 0, null, 0, { isBox: true, text: "", font: headFont, sz: 30, color: "FFFFFF", align: "ctr" });
          shXml += pSp(nextId(), "EndSub", "rect", sw * 0.18, sh * 0.60, sw * 0.64, 84, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 16, color: accSoft, align: "ctr" });
          slides.push(wrapSlide(shXml, true, 3));
        }
        continue;
      }

      shXml += pHeaderShapes(nextId, spec, sw, sh, dk, dk2, acc, accSoft, acc2, titleLt, headFont);

      const designId = 3 + (((page - 3) * stride + offset) % 43);
      const flip = ((tIdx + page) % 2) === 1;

      if (designId === 3) {
        for (let k = 0; k < 5; k++) {
          const y = 128 + k * 74, c = pCol(k);
          shXml += pSp(nextId(), `AgCard_${k}`, cardPrst, 88, y, sw - 140, 58, "FFFFFF", 85, acc, 1.1, null);
          shXml += pIcon(nextId, `AgNum_${k}`, 64, y + 29, 44, c, acc, glyph(k), "FFFFFF");
          shXml += pSp(nextId(), `AgTxt_${k}`, "rect", 102, y + 6, sw - 170, 46, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 15, color: "222222", align: "l" });
        }
      } else if (designId === 4) {
        const cw = (sw - 104) / 5;
        for (let k = 0; k < 5; k++) {
          const cx = 42 + k * (cw + 5), c = pCol(k);
          shXml += pSp(nextId(), `Chev_${k}`, "chevron", cx, 130, cw, 88, c, 0, acc, 1.2, null);
          shXml += pIcon(nextId, `ChevIc_${k}`, cx + cw * 0.5, 254, 46, acc, dk2, glyph(k), dk2);
          shXml += pSp(nextId(), `ChevCard_${k}`, cardPrst, cx + 4, 290, cw - 8, 114, "FFFFFF", 78, acc, 1, null);
          shXml += pSp(nextId(), `ChevTxt_${k}`, "rect", cx + 8, 296, cw - 16, 102, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 12.5, color: "222222", align: "ctr" });
        }
        shXml += pSp(nextId(), "Cb4", cardPrst, 42, sh - 92, sw - 84, 52, dk2, 0, acc, 1.2, null);
        shXml += pSp(nextId(), "Cp4", "roundRect", 52, sh - 83, 110, 34, acc, 0, null, 0, null);
        shXml += pSp(nextId(), "Ct4", "rect", 172, sh - 88, sw - 224, 44, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 12.5, color: "FFFFFF", align: "l" });
      } else if (designId === 5) {
        shXml += pSp(nextId(), "Df0", "ellipse", 48, 210, 130, 64, pCol(0), 0, acc, 1.4, null);
        shXml += pSp(nextId(), "Da1", "rightArrow", 186, 230, 32, 24, acc, 0, null, 0, null);
        shXml += pSp(nextId(), "Df1", cardPrst, 226, 198, 175, 88, pCol(1), 0, acc, 1.4, null);
        shXml += pSp(nextId(), "Da2", "rightArrow", 409, 230, 32, 24, acc, 0, null, 0, null);
        shXml += pSp(nextId(), "Df2", "diamond", 448, 172, 164, 140, acc, 0, dk2, 1.5, null);
        shXml += pSp(nextId(), "Da3", "rightArrow", 620, 230, 34, 24, pCol(3), 0, null, 0, null);
        shXml += pSp(nextId(), "Df3", cardPrst, 662, 194, 250, 96, pCol(3), 0, acc, 1.4, null);
        shXml += pSp(nextId(), "Da4", "downArrow", 518, 322, 24, 32, pCol(4), 0, null, 0, null);
        shXml += pSp(nextId(), "Df4", cardPrst, 416, 364, 228, 76, pCol(4), 0, acc, 1.4, null);
      } else if (designId === 6) {
        const cw = (sw - 126) * 0.5, lx = flip ? (42 + cw + 42) : 42, rl = flip ? 42 : (42 + cw + 42);
        shXml += pSp(nextId(), "C6L", cardPrst, lx, 128, cw, sh - 236, dk, 0, acc, 1.5, null);
        shXml += pIcon(nextId, "Ic6L", lx + 46, 170, 46, acc, null, glyph(0), dk2);
        shXml += pLine(nextId(), "D6L", lx + 18, 206, lx + cw - 18, 206, acc, 1.2);
        shXml += pSp(nextId(), "T6L", "rect", lx + 80, 148, cw - 96, 44, null, 0, null, 0, { isBox: true, text: "", font: headFont, sz: 16, color: accSoft, align: "l" });
        shXml += pSp(nextId(), "B6L", "rect", lx + 16, 216, cw - 32, sh - 340, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 14, color: "FFFFFF", align: "l" });
        shXml += pIcon(nextId, "Ic6M", sw * 0.5, 128 + (sh - 236) * 0.5, 40, acc, "FFFFFF", glyph(9), dk2);
        shXml += pSp(nextId(), "C6R", cardPrst, rl, 128, cw, sh - 236, "FFFFFF", 86, acc, 1.2, null);
        shXml += pSp(nextId(), "S6R", "rect", rl, 146, 7, sh - 272, acc2, 0, null, 0, null);
        shXml += pIcon(nextId, "Ic6R", rl + 48, 170, 46, dk2, acc, glyph(4), acc);
        shXml += pLine(nextId(), "D6R", rl + 20, 206, rl + cw - 18, 206, acc, 1.2);
        shXml += pSp(nextId(), "T6R", "rect", rl + 82, 148, cw - 96, 44, null, 0, null, 0, { isBox: true, text: "", font: headFont, sz: 16, color: titleLt, align: "l" });
        shXml += pSp(nextId(), "B6R", "rect", rl + 20, 216, cw - 36, sh - 340, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 14, color: "222222", align: "l" });
        shXml += pSp(nextId(), "Cb6", cardPrst, 42, sh - 92, sw - 84, 52, dk2, 0, acc, 1.2, null);
        shXml += pSp(nextId(), "Cp6", "roundRect", 52, sh - 83, 110, 34, acc, 0, null, 0, null);
        shXml += pSp(nextId(), "Ct6", "rect", 172, sh - 88, sw - 224, 44, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 12.5, color: "FFFFFF", align: "l" });
      } else if (designId === 7) {
        const cw = (sw - 124) / 3;
        for (let k = 0; k < 3; k++) {
          const cx = 42 + k * (cw + 20), c = pCol(k);
          shXml += pSp(nextId(), `P7_${k}`, cardPrst, cx, 134, cw, sh - 180, "FFFFFF", 88, c, 1.3, null);
          shXml += pSp(nextId(), `C7_${k}`, "rect", cx, 134, cw, 56, c, 0, null, 0, null);
          shXml += pIcon(nextId, `Ic7_${k}`, cx + cw * 0.5, 190, 48, acc, "FFFFFF", glyph(k + 2), dk2);
          shXml += pSp(nextId(), `H7_${k}`, "rect", cx + 10, 140, cw - 20, 34, null, 0, null, 0, { isBox: true, text: "", font: headFont, sz: 15, color: "FFFFFF", align: "ctr" });
          shXml += pSp(nextId(), `B7_${k}`, "rect", cx + 14, 224, cw - 28, sh - 282, null, 0, null, 0, { isBox: true, text: "", font: altFont, sz: 13.5, color: "222222", align: "l" });
        }
      } else if (designId === 8) {
        shXml += pSp(nextId(), "Sp8", "rect", 82, 170, sw - 164, 6, acc, 0, null, 0, null);
        const cw = (sw - 126) / 4;
        for (let k = 0; k < 4; k++) {
          const cx = 42 + k * (cw + 14), mx = cx + cw * 0.5, c = pCol(k);
          shXml += pLine(nextId(), `Vl8_${k}`, mx, 174, mx, 224, acc, 1.8);
          shXml += pIcon(nextId, `Ic8_${k}`, mx, 173, 46, c, "FFFFFF", glyph(k), "FFFFFF");
          shXml += pSp(nextId(), `Pc8_${k}`, cardPrst, cx, 224, cw, sh - 274, "FFFFFF", 88, c, 1.25, null);
          shXml += pSp(nextId(), `Cap8_${k}`, "rect", cx, 224, cw, 34, c, 0, null, 0, null);
          shXml += pSp(nextId(), `Ph8_${k}`, "rect", cx + 6, 226, cw - 12, 30, null, 0, null, 0, { isBox: true, text: "", font: headFont, sz: 13, color: "FFFFFF", align: "ctr" });
          shXml += pSp(nextId(), `Pb8_${k}`, "rect", cx + 8, 266, cw - 16, sh - 324, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 12.5, color: "222222", align: "l" });
        }
      } else if (designId === 9) {
        const gl = ["S", "W", "O", "T"], cw = (sw - 116) * 0.5, ch = (sh - 196) * 0.5;
        for (let k = 0; k < 4; k++) {
          const cx = k % 2 === 0 ? 46 : 46 + cw + 24, cy = k < 2 ? 128 : 128 + ch + 18, c = pCol(k);
          shXml += pSp(nextId(), `Sw9_${k}`, cardPrst, cx, cy, cw, ch, "FFFFFF", 85, c, 1.5, null);
          shXml += pSp(nextId(), `Sws9_${k}`, "rect", cx, cy, 10, ch, c, 0, null, 0, null);
          shXml += pIcon(nextId, `Ic9_${k}`, cx + 38, cy + 32, 36, c, null, flip ? glyph(k) : gl[k], "FFFFFF");
          shXml += pSp(nextId(), `Swt9_${k}`, "rect", cx + 64, cy + 12, cw - 76, 36, null, 0, null, 0, { isBox: true, text: "", font: headFont, sz: 15, color: c, align: "l" });
          shXml += pSp(nextId(), `Swb9_${k}`, "rect", cx + 20, cy + 54, cw - 30, ch - 62, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 12.5, color: "222222", align: "l" });
        }
        shXml += pSp(nextId(), "Swc9", "diamond", sw * 0.5 - 22, 128 + ch + 9 - 22, 44, 44, acc, 0, "FFFFFF", 2, null);
      } else if (designId === 10) {
        const cw = (sw - 172) / 3;
        for (let k = 0; k < 3; k++) {
          const cx = 42 + k * (cw + 44), c = pCol(k + 1);
          shXml += pSp(nextId(), `Ip10_${k}`, cardPrst, cx, 148, cw, 240, "FFFFFF", 88, c, 1.5, null);
          shXml += pSp(nextId(), `Iph10_${k}`, "rect", cx, 148, cw, 44, c, 0, null, 0, null);
          shXml += pIcon(nextId, `Ic10_${k}`, cx + cw * 0.5, 192, 44, acc, "FFFFFF", glyph(k + 5), dk2);
          shXml += pSp(nextId(), `Ipb10_${k}`, "rect", cx + 12, 224, cw - 24, 152, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 13.5, color: "222222", align: "l" });
          if (k < 2) shXml += pSp(nextId(), `Ipa10_${k}`, "rightArrow", cx + cw + 7, 250, 30, 28, acc, 0, null, 0, null);
        }
        shXml += pSp(nextId(), "Ipf10", cardPrst, 42, sh - 102, sw - 84, 54, dk2, 0, acc, 1.2, null);
        shXml += pSp(nextId(), "Ipt10", "rect", 58, sh - 96, sw - 116, 42, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 13, color: "FFFFFF", align: "ctr" });
      } else if (designId === 11) {
        const cw = 340, ch = 152, pos = [[90, 132], [sw - 90 - cw, 132], [sw - 90 - cw, 316], [90, 316]];
        for (let k = 0; k < 4; k++) {
          const c = pCol(k);
          shXml += pSp(nextId(), `Pd11_${k}`, cardPrst, pos[k][0], pos[k][1], cw, ch, "FFFFFF", 88, c, 1.5, null);
          shXml += pIcon(nextId, `Ic11_${k}`, pos[k][0] + 34, pos[k][1] + 34, 40, c, null, glyph(k), "FFFFFF");
          shXml += pSp(nextId(), `Pdb11_${k}`, "rect", pos[k][0] + 62, pos[k][1] + 16, cw - 74, ch - 28, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 13, color: "222222", align: "l" });
        }
        shXml += pIcon(nextId, "Ic11C", sw * 0.5, 300, 84, acc, dk2, "\u21BB", dk2);
      } else if (designId === 12) {
        const topW = 240, midW = 220, bw = 176;
        shXml += pSp(nextId(), "Org0", cardPrst, sw * 0.5 - topW * 0.5, 128, topW, 56, dk2, 0, acc, 1.5, null);
        shXml += pSp(nextId(), "Ot0", "rect", sw * 0.5 - topW * 0.5 + 8, 132, topW - 16, 48, null, 0, null, 0, { isBox: true, text: "", font: headFont, sz: 14, color: "FFFFFF", align: "ctr" });
        shXml += pLine(nextId(), "Olv0", sw * 0.5, 184, sw * 0.5, 212, acc, 2);
        shXml += pLine(nextId(), "Olh1", sw * 0.27, 212, sw * 0.73, 212, acc, 2);
        const mx = [sw * 0.27 - midW * 0.5, sw * 0.73 - midW * 0.5];
        for (let k = 0; k < 2; k++) {
          const cx = mx[k] + midW * 0.5;
          shXml += pLine(nextId(), `Olv1_${k}`, cx, 212, cx, 232, acc, 2);
          shXml += pSp(nextId(), `Org1_${k}`, cardPrst, mx[k], 232, midW, 54, dk, 0, acc, 1.3, null);
          shXml += pSp(nextId(), `Ot1_${k}`, "rect", mx[k] + 8, 236, midW - 16, 46, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 13, color: "FFFFFF", align: "ctr" });
          shXml += pLine(nextId(), `Olv2_${k}`, cx, 286, cx, 326, acc, 1.6);
        }
        shXml += pLine(nextId(), "Olh2A", sw * 0.15, 326, sw * 0.39, 326, acc, 1.6);
        shXml += pLine(nextId(), "Olh2B", sw * 0.61, 326, sw * 0.85, 326, acc, 1.6);
        const bx = [sw * 0.15, sw * 0.39, sw * 0.61, sw * 0.85];
        for (let k = 0; k < 4; k++) {
          shXml += pLine(nextId(), `Olv3_${k}`, bx[k], 326, bx[k], 350, acc, 1.6);
          shXml += pSp(nextId(), `Org2_${k}`, cardPrst, bx[k] - bw * 0.5, 350, bw, 118, "FFFFFF", 88, pCol(k + 2), 1.25, null);
          shXml += pSp(nextId(), `Ot2_${k}`, "rect", bx[k] - bw * 0.5 + 6, 356, bw - 12, 106, null, 0, null, 0, { isBox: true, text: "", font: altFont, sz: 12.5, color: "222222", align: "ctr" });
        }
      } else if (designId === 13 || designId === 14) {
        const levels = designId === 13 ? 5 : 4, inv = designId === 13, rh = (sh - 190) / levels - 10;
        for (let k = 0; k < levels; k++) {
          const frac = inv ? (1 - k * 0.14) : (0.36 + k * 0.18), bw = 620 * frac, c = pCol(k);
          const x = designId === 14 ? (flip ? (sw - 680 + (620 - bw) * 0.5) : (60 + (620 - bw) * 0.5)) : (sw * 0.5 - bw * 0.5), y = 132 + k * (rh + 10);
          shXml += pSp(nextId(), `Fp_${k}`, "roundRect", x, y, bw, rh, c, 0, acc, 1.2, null);
          shXml += pSp(nextId(), `Fpt_${k}`, "rect", x + 12, y + 4, bw - 24, rh - 8, null, 0, null, 0, { isBox: true, text: "", font: headFont, sz: 14, color: "FFFFFF", align: "ctr" });
          if (designId === 14) {
            const rx = flip ? 42 : 700;
            shXml += pSp(nextId(), `Fpr_${k}`, cardPrst, rx, y, sw - 742, rh, "FFFFFF", 85, c, 1, null);
            shXml += pSp(nextId(), `Fprb_${k}`, "rect", rx + 8, y + 4, sw - 758, rh - 8, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 12.5, color: "222222", align: "l" });
          }
        }
      } else if (designId === 15) {
        shXml += pSp(nextId(), "V2L", "ellipse", sw * 0.5 - 260, 140, 310, 310, pCol(0), 75, acc, 2, null);
        shXml += pSp(nextId(), "V2R", "ellipse", sw * 0.5 - 50, 140, 310, 310, pCol(3), 75, acc, 2, null);
        shXml += pIcon(nextId, "V2C", sw * 0.5, 295, 54, acc, "FFFFFF", glyph(7), dk2);
        shXml += pSp(nextId(), "V2TL", "rect", sw * 0.5 - 235, 225, 170, 140, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 14, color: "FFFFFF", align: "ctr" });
        shXml += pSp(nextId(), "V2TR", "rect", sw * 0.5 + 65, 225, 170, 140, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 14, color: "FFFFFF", align: "ctr" });
      } else if (designId === 16) {
        shXml += pSp(nextId(), "V3A", "ellipse", sw * 0.5 - 130, 126, 260, 260, pCol(1), 72, acc, 1.8, null);
        shXml += pSp(nextId(), "V3B", "ellipse", sw * 0.5 - 220, 232, 260, 260, pCol(3), 72, acc, 1.8, null);
        shXml += pSp(nextId(), "V3C", "ellipse", sw * 0.5 - 40, 232, 260, 260, pCol(4), 72, acc, 1.8, null);
        shXml += pIcon(nextId, "V3Ic", sw * 0.5, 305, 44, acc, "FFFFFF", glyph(3), dk2);
      } else if (designId === 17) {
        const cx = sw * 0.5, cy = 310, pts = [[150, 170], [150, 310], [150, 450], [sw - 150, 170], [sw - 150, 310], [sw - 150, 450]];
        for (let k = 0; k < 6; k++) {
          const c = pCol(k);
          shXml += pLine(nextId(), `Ml_${k}`, cx, cy, pts[k][0], pts[k][1], acc, 1.8);
          shXml += pSp(nextId(), `Mb_${k}`, cardPrst, pts[k][0] - 110, pts[k][1] - 34, 220, 68, "FFFFFF", 88, c, 1.5, null);
          shXml += pSp(nextId(), `Ms_${k}`, "rect", pts[k][0] - 110, pts[k][1] - 34, 10, 68, c, 0, null, 0, null);
          shXml += pSp(nextId(), `Mt_${k}`, "rect", pts[k][0] - 94, pts[k][1] - 28, 198, 56, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 13, color: "222222", align: "l" });
        }
        shXml += pSp(nextId(), "Mhub", nodePrst, cx - 95, cy - 60, 190, 120, dk2, 0, acc, 2.2, null);
        shXml += pSp(nextId(), "Mht", "rect", cx - 80, cy - 42, 160, 84, null, 0, null, 0, { isBox: true, text: "", font: headFont, sz: 16, color: "FFFFFF", align: "ctr" });
      } else if (designId === 18) {
        const starts = [260, 370, 500, 640], widths = [220, 260, 250, 240];
        for (let k = 0; k < 4; k++) {
          const y = 148 + k * 84, c = pCol(k);
          shXml += pSp(nextId(), `Gl_${k}`, cardPrst, 42, y, 196, 58, "FFFFFF", 85, c, 1.2, null);
          shXml += pSp(nextId(), `Glt_${k}`, "rect", 50, y + 6, 180, 46, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 13, color: "222222", align: "l" });
          shXml += pSp(nextId(), `Gtr_${k}`, "rect", 254, y + 26, sw - 296, 6, "E2E8F0", 0, null, 0, null);
          shXml += pSp(nextId(), `Gb_${k}`, "roundRect", starts[k], y + 10, widths[k], 38, c, 0, acc, 1.2, null);
          shXml += pSp(nextId(), `Gd_${k}`, "diamond", starts[k] + widths[k] - 12, y + 17, 24, 24, acc, 0, "FFFFFF", 1.2, null);
        }
      } else if (designId === 19) {
        shXml += pSp(nextId(), "Ax19", "rect", 56, 306, sw - 112, 6, acc, 0, null, 0, null);
        for (let k = 0; k < 4; k++) {
          const mx = 140 + k * 225, up = ((k + (flip ? 1 : 0)) % 2) === 0, cy = up ? 132 : 376, c = pCol(k);
          shXml += pLine(nextId(), `L19_${k}`, mx, 309, mx, up ? 242 : 376, c, 2);
          shXml += pIcon(nextId, `Ic19_${k}`, mx, 309, 36, c, "FFFFFF", glyph(k), "FFFFFF");
          shXml += pSp(nextId(), `C19_${k}`, cardPrst, mx - 98, cy, 196, 110, "FFFFFF", 88, c, 1.4, null);
          shXml += pSp(nextId(), `T19_${k}`, "rect", mx - 90, cy + 8, 180, 94, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 12.5, color: "222222", align: "ctr" });
        }
      } else if (designId === 20) {
        for (let k = 0; k < 4; k++) {
          const x = 52 + k * 214, h = 110 + k * 66, y = sh - 46 - h;
          shXml += pSp(nextId(), `St20_${k}`, cardPrst, x, y, 200, h, pCol(k), 0, acc, 1.3, null);
          shXml += pSp(nextId(), `Stb20_${k}`, "rect", x + 10, y + 12, 180, h - 24, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 13, color: "FFFFFF", align: "ctr" });
        }
        shXml += pIcon(nextId, "Ic20", sw - 125, 146, 54, acc, "FFFFFF", glyph(8), dk2);
      } else if (designId === 21) {
        shXml += pLine(nextId(), "Fbsp", 60, 305, 700, 305, dk2, 4);
        shXml += pSp(nextId(), "Fbhd", cardPrst, 700, 250, 210, 110, dk2, 0, acc, 1.8, null);
        shXml += pSp(nextId(), "Fbht", "rect", 712, 260, 186, 90, null, 0, null, 0, { isBox: true, text: "", font: headFont, sz: 15, color: "FFFFFF", align: "ctr" });
        const xs = [160, 430, 160, 430];
        for (let k = 0; k < 4; k++) {
          const top = k < 2, bx = xs[k], cy = top ? 142 : 386, c = pCol(k + 1);
          shXml += pLine(nextId(), `Fbr_${k}`, bx + 95, top ? 228 : 386, bx + 150, 305, acc, 2);
          shXml += pSp(nextId(), `Fbc_${k}`, cardPrst, bx, cy, 220, 86, "FFFFFF", 88, c, 1.4, null);
          shXml += pSp(nextId(), `Fbt_${k}`, "rect", bx + 10, cy + 8, 200, 70, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 13, color: "222222", align: "l" });
        }
      } else if (designId === 22) {
        shXml += pSp(nextId(), "Gbl", cardPrst, 46, 168, 220, 310, pCol(0), 0, acc, 1.4, null);
        shXml += pSp(nextId(), "Gbr", cardPrst, sw - 266, 168, 220, 310, pCol(3), 0, acc, 1.4, null);
        shXml += pSp(nextId(), "Gbm", "chevron", 282, 238, sw - 564, 110, acc, 0, dk2, 1.4, null);
        shXml += pSp(nextId(), "Gblt", "rect", 58, 184, 196, 278, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 13.5, color: "FFFFFF", align: "ctr" });
        shXml += pSp(nextId(), "Gbrt", "rect", sw - 254, 184, 196, 278, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 13.5, color: "FFFFFF", align: "ctr" });
        shXml += pSp(nextId(), "Gbmt", "rect", 298, 252, sw - 596, 82, null, 0, null, 0, { isBox: true, text: "", font: headFont, sz: 15, color: dk2, align: "ctr" });
      } else if (designId === 23) {
        const szs = [340, 260, 180, 100], cx = flip ? (sw - 250) : 250, cy = 310, rx = flip ? 46 : 468;
        for (let k = 0; k < 4; k++) {
          const ry = 148 + k * 84, c = pCol(k);
          shXml += pSp(nextId(), `On_${k}`, "ellipse", cx - szs[k] * 0.5, cy - szs[k] * 0.5, szs[k], szs[k], c, 0, "FFFFFF", 1.5, null);
          shXml += pSp(nextId(), `Onc_${k}`, cardPrst, rx, ry, sw - 512, 68, "FFFFFF", 88, c, 1.4, null);
          shXml += pSp(nextId(), `Ons_${k}`, "rect", rx, ry, 10, 68, c, 0, null, 0, null);
          shXml += pSp(nextId(), `Ont_${k}`, "rect", rx + 20, ry + 8, sw - 542, 52, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 13, color: "222222", align: "l" });
        }
      } else if (designId === 24) {
        for (let r = 0; r < 2; r++) {
          const ly = 136 + r * 184, c = pCol(r * 2);
          shXml += pSp(nextId(), `Swl_${r}`, cardPrst, 42, ly, sw - 84, 166, "FFFFFF", 75, c, 1.25, null);
          shXml += pSp(nextId(), `Swh_${r}`, "rect", 42, ly, 148, 166, c, 0, null, 0, null);
          shXml += pSp(nextId(), `Swht_${r}`, "rect", 50, ly + 18, 132, 130, null, 0, null, 0, { isBox: true, text: "", font: headFont, sz: 14, color: "FFFFFF", align: "ctr" });
          for (let col = 0; col < 3; col++) {
            const sx = 212 + col * 238;
            shXml += pSp(nextId(), `Swb_${r}_${col}`, cardPrst, sx, ly + 26, 206, 114, "FFFFFF", 0, c, 1.3, null);
            shXml += pSp(nextId(), `Swbt_${r}_${col}`, "rect", sx + 10, ly + 34, 186, 98, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 12.5, color: "222222", align: "ctr" });
            if (col < 2) shXml += pSp(nextId(), `Swa_${r}_${col}`, "rightArrow", sx + 211, ly + 71, 22, 22, acc, 0, null, 0, null);
          }
        }
      } else if (designId === 25) {
        const pcts = [0.85, 0.72, 0.92], cw = (sw - 124) / 3;
        for (let k = 0; k < 3; k++) {
          const cx = 42 + k * (cw + 20), c = pCol(k);
          shXml += pSp(nextId(), `Kp_${k}`, cardPrst, cx, 136, cw, 226, "FFFFFF", 88, c, 1.5, null);
          shXml += pSp(nextId(), `Kpv_${k}`, "rect", cx + 14, 154, cw - 28, 76, null, 0, null, 0, { isBox: true, text: "", font: headFont, sz: 32, color: c, align: "ctr", bold: true });
          shXml += pSp(nextId(), `Kpl_${k}`, "rect", cx + 14, 232, cw - 28, 64, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 13, color: "222222", align: "ctr" });
          shXml += pSp(nextId(), `Kpb_${k}`, "roundRect", cx + 24, 320, cw - 48, 14, "E2E8F0", 0, null, 0, null);
          shXml += pSp(nextId(), `Kpf_${k}`, "roundRect", cx + 24, 320, (cw - 48) * pcts[k], 14, c, 0, null, 0, null);
        }
        shXml += pSp(nextId(), "Kpsum", cardPrst, 42, 384, sw - 84, 110, dk, 0, acc, 1.25, null);
        shXml += pSp(nextId(), "Kpst", "rect", 60, 396, sw - 120, 86, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 14, color: "FFFFFF", align: "l" });
      } else if (designId === 26) {
        shXml += pSp(nextId(), "Qbg", cardPrst, 70, 144, sw - 140, 320, dk2, 0, acc, 2, null);
        shXml += pSp(nextId(), "Qbar", "rect", 70, 144, 14, 320, acc, 0, null, 0, null);
        shXml += pIcon(nextId, "IcQ", 140, 206, 60, acc, "FFFFFF", "\u275D", dk2);
        shXml += pLine(nextId(), "Qdiv", 190, 390, sw - 130, 390, acc, 1.4);
        shXml += pSp(nextId(), "Qt", "rect", 186, 174, sw - 296, 198, null, 0, null, 0, { isBox: true, text: "", font: headFont, sz: 22, color: "FFFFFF", align: "l" });
        shXml += pSp(nextId(), "Qa", "rect", 186, 400, sw - 296, 46, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 14, color: accSoft, align: "l" });
      } else if (designId === 27) {
        const cw = (sw - 108) * 0.5, rx = 42 + cw + 24, cL = pCol(3), cR = pCol(4);
        shXml += pSp(nextId(), "Pr1", cardPrst, 42, 128, cw, 232, "FFFFFF", 88, cL, 1.5, null);
        shXml += pSp(nextId(), "Prh1", "rect", 42, 128, cw, 42, cL, 0, null, 0, null);
        shXml += pIcon(nextId, "IcPr1", 72, 149, 32, "FFFFFF", null, glyph(8), cL);
        shXml += pSp(nextId(), "Prt1", "rect", 56, 180, cw - 28, 168, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 13.5, color: "222222", align: "l" });
        shXml += pSp(nextId(), "Pr2", cardPrst, rx, 128, cw, 232, "FFFFFF", 88, cR, 1.5, null);
        shXml += pSp(nextId(), "Prh2", "rect", rx, 128, cw, 42, cR, 0, null, 0, null);
        shXml += pIcon(nextId, "IcPr2", rx + 30, 149, 32, "FFFFFF", null, glyph(6), cR);
        shXml += pSp(nextId(), "Prt2", "rect", rx + 14, 180, cw - 28, 168, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 13.5, color: "222222", align: "l" });
        shXml += pSp(nextId(), "Pr3", cardPrst, 42, 378, sw - 84, 118, dk2, 0, acc, 1.5, null);
        shXml += pSp(nextId(), "Prt3", "rect", 60, 390, sw - 120, 94, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 14, color: "FFFFFF", align: "l" });
      } else if (designId === 28) {
        for (let k = 0; k < 6; k++) {
          const r = Math.floor(k / 3), col = k % 3;
          const x = (flip ? 380 : 52) + col * 170 + (r === 1 ? 85 : 0), y = 148 + r * 144;
          shXml += pSp(nextId(), `Hex_${k}`, "hexagon", x, y, 152, 132, pCol(k), 0, accSoft, 1.4, null);
          shXml += pSp(nextId(), `Hext_${k}`, "rect", x + 16, y + 24, 120, 84, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 12.5, color: "FFFFFF", align: "ctr" });
        }
        const sx = flip ? 42 : 640;
        shXml += pSp(nextId(), "Hexs", cardPrst, sx, 136, sw - 682, sh - 186, "FFFFFF", 86, acc, 1.4, null);
        shXml += pSp(nextId(), "Hexst", "rect", sx + 14, 150, sw - 710, sh - 214, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 13.5, color: "222222", align: "l" });
      } else if (designId === 29) {
        const vx = flip ? (sw - 422) : 42, rx = flip ? 42 : 464;
        shXml += pSp(nextId(), "VisL", cardPrst, vx, 132, 380, sh - 182, "FFFFFF", 80, acc, 1.6, null);
        shXml += pIcon(nextId, "IcV29", vx + 190, 132 + (sh - 182) * 0.5, 64, dk2, acc, glyph(1), acc);
        for (let k = 0; k < 4; k++) {
          const y = 132 + k * 90, c = pCol(k);
          shXml += pSp(nextId(), `Vr_${k}`, cardPrst, rx, y, sw - 506, 76, "FFFFFF", 88, c, 1.25, null);
          shXml += pIcon(nextId, `IcVr_${k}`, rx + 32, y + 38, 40, c, null, glyph(k), "FFFFFF");
          shXml += pSp(nextId(), `Vrt_${k}`, "rect", rx + 62, y + 8, sw - 580, 60, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 13, color: "222222", align: "l" });
        }
      } else if (designId === 30) {
        shXml += pStyledTable(nextId, 5, 4, 42, 134, sw - 84, sh - 190, dk2, acc2, headFont, bodyFont);
      } else if (designId === 31) {
        shXml += pLine(nextId(), "Sp31", sw * 0.5, 134, sw * 0.5, sh - 56, acc, 2.5);
        for (let k = 0; k < 3; k++) {
          const y = 138 + k * 116, left = ((k + (flip ? 1 : 0)) % 2) === 0, cx = left ? 56 : sw * 0.5 + 44, cw = sw * 0.5 - 100, c = pCol(k);
          shXml += pSp(nextId(), `Ac31_${k}`, cardPrst, cx, y, cw, 96, "FFFFFF", 88, c, 1.4, null);
          shXml += pIcon(nextId, `Ic31_${k}`, sw * 0.5, y + 48, 44, c, "FFFFFF", glyph(k), "FFFFFF");
          shXml += pSp(nextId(), `Act31_${k}`, "rect", cx + 14, y + 10, cw - 28, 76, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 13, color: "222222", align: "l" });
        }
      } else if (designId === 32) {
        const sw2 = (sw - 108) * 0.5, bH = [90, 145, 120, 178, 155];
        shXml += pSp(nextId(), "St32A", cardPrst, 42, 130, sw2, 92, pCol(0), 0, acc, 1.4, null);
        shXml += pSp(nextId(), "St32B", cardPrst, 42 + sw2 + 24, 130, sw2, 92, pCol(3), 0, acc, 1.4, null);
        shXml += pSp(nextId(), "St32AT", "rect", 56, 140, sw2 - 28, 72, null, 0, null, 0, { isBox: true, text: "", font: headFont, sz: 18, color: "FFFFFF", align: "ctr" });
        shXml += pSp(nextId(), "St32BT", "rect", 56 + sw2 + 24, 140, sw2 - 28, 72, null, 0, null, 0, { isBox: true, text: "", font: headFont, sz: 18, color: "FFFFFF", align: "ctr" });
        shXml += pSp(nextId(), "Bcard32", cardPrst, 42, 238, sw - 84, sh - 286, "FFFFFF", 88, acc, 1.25, null);
        for (let b = 0; b < 5; b++) {
          const bh = bH[(b + tIdx) % 5];
          shXml += pSp(nextId(), `Bar32_${b}`, "rect", 110 + b * 155, sh - 76 - bh, 82, bh, pCol(b), 0, null, 0, null);
        }
      } else if (designId === 33) {
        const cx = sw * 0.5, cy = 312, R = 148;
        shXml += pSp(nextId(), "Ring33", "ellipse", cx - R, cy - R, R * 2, R * 2, null, 0, acc, 3, null);
        for (let k = 0; k < 5; k++) {
          const ang = -Math.PI / 2 + k * (Math.PI * 2 / 5), nx = cx + Math.cos(ang) * R, ny = cy + Math.sin(ang) * R, c = pCol(k);
          shXml += pIcon(nextId, `Ic33_${k}`, nx, ny, 56, c, "FFFFFF", glyph(k), "FFFFFF");
          const bx = nx < cx - 30 ? nx - 190 : (nx > cx + 30 ? nx + 40 : nx - 90), by = ny < cy - 50 ? ny - 54 : (ny > cy + 50 ? ny + 34 : ny - 26);
          shXml += pSp(nextId(), `C33_${k}`, cardPrst, bx, by, 156, 54, "FFFFFF", 86, c, 1.2, null);
          shXml += pSp(nextId(), `T33_${k}`, "rect", bx + 6, by + 4, 144, 46, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 12, color: "222222", align: "ctr" });
        }
      } else if (designId === 34) {
        for (let k = 0; k < 3; k++) {
          const y = 130 + k * 96, c = pCol(k);
          shXml += pSp(nextId(), `Kt34_${k}`, cardPrst, 46, y, sw - 92, 80, "FFFFFF", 88, c, 1.4, null);
          shXml += pSp(nextId(), `Kts34_${k}`, "rect", 46, y, 86, 80, c, 0, null, 0, null);
          shXml += pIcon(nextId, `Ikt34_${k}`, 89, y + 40, 44, acc, "FFFFFF", glyph(k), dk2);
          shXml += pSp(nextId(), `Ktb34_${k}`, "rect", 148, y + 10, sw - 210, 60, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 14, color: "222222", align: "l" });
        }
        shXml += pSp(nextId(), "Ktf34", cardPrst, 46, sh - 102, sw - 92, 56, dk2, 0, acc, 1.3, null);
        shXml += pSp(nextId(), "Ktft34", "rect", 66, sh - 94, sw - 132, 40, null, 0, null, 0, { isBox: true, text: "", font: headFont, sz: 14, color: accSoft, align: "ctr" });
      } else if (designId === 35) {
        shXml += pSp(nextId(), "M35ln", "rect", 68, 178, sw - 136, 8, dk2, 0, acc, 1, null);
        const cw = (sw - 126) / 4;
        for (let k = 0; k < 4; k++) {
          const cx = 42 + k * (cw + 14), mx = cx + cw * 0.5, c = pCol(k);
          shXml += pSp(nextId(), `M35d_${k}`, "diamond", mx - 24, 158, 48, 48, c, 0, acc, 1.5, null);
          shXml += pSp(nextId(), `M35c_${k}`, cardPrst, cx, 224, cw, sh - 274, "FFFFFF", 88, c, 1.3, null);
          shXml += pSp(nextId(), `M35h_${k}`, "rect", cx + 10, 232, cw - 20, 40, null, 0, null, 0, { isBox: true, text: "", font: headFont, sz: 14, color: c, align: "ctr" });
          shXml += pSp(nextId(), `M35b_${k}`, "rect", cx + 10, 278, cw - 20, sh - 340, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 12.5, color: "222222", align: "l" });
        }
      } else if (designId === 36) {
        const cw = (sw - 170) / 3;
        for (let k = 0; k < 3; k++) {
          const cx = 42 + k * (cw + 43), c = pCol(k + 1);
          shXml += pSp(nextId(), `Bta36_${k}`, cardPrst, cx, 132, cw, 244, "FFFFFF", 86, c, 1.5, null);
          shXml += pSp(nextId(), `Btah36_${k}`, "rect", cx, 132, cw, 46, c, 0, null, 0, null);
          shXml += pSp(nextId(), `Btatt_${k}`, "rect", cx + 10, 138, cw - 20, 34, null, 0, null, 0, { isBox: true, text: "", font: headFont, sz: 14, color: "FFFFFF", align: "ctr" });
          shXml += pSp(nextId(), `Btab_${k}`, "rect", cx + 12, 188, cw - 24, 176, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 13, color: "222222", align: "l" });
          if (k < 2) shXml += pIcon(nextId, `Btaa_${k}`, cx + cw + 21.5, 250, 34, acc, "FFFFFF", glyph(9), dk2);
        }
        shXml += pSp(nextId(), "Btaf36", cardPrst, 42, 396, sw - 84, 94, dk2, 0, acc, 1.4, null);
        shXml += pSp(nextId(), "Btaft36", "rect", 62, 408, sw - 124, 70, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 14, color: "FFFFFF", align: "l" });
      } else if (designId === 37) {
        shXml += pSp(nextId(), "Ax37h", "rightArrow", 90, 304, sw - 130, 16, acc, 0, null, 0, null);
        shXml += pSp(nextId(), "Ax37v", "downArrow", 482, 126, 16, sh - 170, acc, 0, null, 0, null);
        const cw = (sw - 168) * 0.5, ch = (sh - 210) * 0.5;
        for (let k = 0; k < 4; k++) {
          const cx = k % 2 === 0 ? 70 : 522, cy = k < 2 ? 132 : 332, c = pCol(k);
          shXml += pSp(nextId(), `Ei37_${k}`, cardPrst, cx, cy, cw, ch, "FFFFFF", 88, c, 1.5, null);
          shXml += pIcon(nextId, `Iei37_${k}`, cx + 28, cy + 28, 32, c, null, glyph(k), "FFFFFF");
          shXml += pSp(nextId(), `Tei37_${k}`, "rect", cx + 52, cy + 12, cw - 66, 34, null, 0, null, 0, { isBox: true, text: "", font: headFont, sz: 14, color: c, align: "l" });
          shXml += pSp(nextId(), `Bei37_${k}`, "rect", cx + 16, cy + 50, cw - 28, ch - 58, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 12.5, color: "222222", align: "l" });
        }
      } else if (designId === 38) {
        shXml += pSp(nextId(), "Arc38", "ellipse", 120, 150, sw - 240, 300, null, 0, acc, 2.5, null);
        const cw = (sw - 126) / 4;
        for (let k = 0; k < 4; k++) {
          const cx = 42 + k * (cw + 14), c = pCol(k);
          shXml += pSp(nextId(), `Rc38_${k}`, cardPrst, cx, 210, cw, sh - 260, "FFFFFF", 88, c, 1.4, null);
          shXml += pIcon(nextId, `Ri38_${k}`, cx + cw * 0.5, 198, 52, c, "FFFFFF", glyph(k), "FFFFFF");
          shXml += pSp(nextId(), `Rh38_${k}`, "rect", cx + 10, 232, cw - 20, 38, null, 0, null, 0, { isBox: true, text: "", font: headFont, sz: 14, color: c, align: "ctr" });
          shXml += pSp(nextId(), `Rb38_${k}`, "rect", cx + 10, 276, cw - 20, sh - 340, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 12.5, color: "222222", align: "l" });
        }
      } else if (designId === 39) {
        for (let k = 0; k < 5; k++) {
          const y = 128 + k * 74, x = ((k + (flip ? 1 : 0)) % 2 === 0) ? 70 : 380, c = pCol(k);
          if (k < 4) shXml += pLine(nextId(), `Zl39_${k}`, x + 230, y + 32, (x < 200 ? 380 : 70) + 230, y + 106, acc, 2);
          shXml += pSp(nextId(), `Zc39_${k}`, cardPrst, x, y, 480, 62, "FFFFFF", 88, c, 1.4, null);
          shXml += pIcon(nextId, `Zi39_${k}`, x + 32, y + 31, 38, c, "FFFFFF", glyph(k), "FFFFFF");
          shXml += pSp(nextId(), `Zt39_${k}`, "rect", x + 62, y + 8, 404, 46, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 13.5, color: "222222", align: "l" });
        }
      } else if (designId === 40) {
        const cx = sw * 0.5, cy = 314, R = 148;
        for (let k = 0; k < 6; k++) {
          const ang = -Math.PI / 2 + k * (Math.PI / 3), nx = cx + Math.cos(ang) * R, ny = cy + Math.sin(ang) * R, c = pCol(k);
          shXml += pLine(nextId(), `Hl40_${k}`, cx, cy, nx, ny, acc, 2);
          shXml += pSp(nextId(), `Hx40_${k}`, "hexagon", nx - 64, ny - 54, 128, 108, c, 0, accSoft, 1.4, null);
          shXml += pSp(nextId(), `Ht40_${k}`, "rect", nx - 48, ny - 34, 96, 68, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 11.5, color: "FFFFFF", align: "ctr" });
        }
        shXml += pSp(nextId(), "Hxc40", "hexagon", cx - 72, cy - 62, 144, 124, dk2, 0, acc, 2.2, null);
        shXml += pSp(nextId(), "Htc40", "rect", cx - 54, cy - 38, 108, 76, null, 0, null, 0, { isBox: true, text: "", font: headFont, sz: 14, color: "FFFFFF", align: "ctr" });
      } else if (designId === 41) {
        shXml += pStyledTable(nextId, 6, 4, 42, 134, sw - 84, sh - 190, dk2, acc2, headFont, bodyFont);
      } else if (designId === 42) {
        shXml += pSp(nextId(), "Hb42", cardPrst, 42, 132, 520, sh - 182, "FFFFFF", 86, acc, 1.3, null);
        const bw = [340, 260, 410, 290, 380, 210];
        for (let k = 0; k < 6; k++) {
          const y = 154 + k * 54;
          shXml += pSp(nextId(), `Br42t_${k}`, "rect", 64, y + 10, 476, 18, "E2E8F0", 0, null, 0, null);
          shXml += pSp(nextId(), `Br42_${k}`, "roundRect", 64, y + 8, bw[(k + tIdx) % 6], 22, pCol(k), 0, null, 0, null);
        }
        shXml += pSp(nextId(), "In42a", cardPrst, 584, 132, sw - 626, 170, dk2, 0, acc, 1.4, null);
        shXml += pSp(nextId(), "Int42a", "rect", 600, 144, sw - 658, 146, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 13.5, color: "FFFFFF", align: "l" });
        shXml += pSp(nextId(), "In42b", cardPrst, 584, 320, sw - 626, 170, "FFFFFF", 88, acc2, 1.4, null);
        shXml += pSp(nextId(), "Int42b", "rect", 600, 332, sw - 658, 146, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 13.5, color: "222222", align: "l" });
      } else if (designId === 43) {
        for (let k = 0; k < 3; k++) {
          const y = 148 + k * 114;
          shXml += pSp(nextId(), `Bwl43_${k}`, cardPrst, 42, y, 270, 92, pCol(k), 0, acc, 1.3, null);
          shXml += pSp(nextId(), `Bwlt43_${k}`, "rect", 54, y + 10, 246, 72, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 12.5, color: "FFFFFF", align: "ctr" });
          shXml += pLine(nextId(), `Bwll_${k}`, 312, y + 46, sw * 0.5 - 66, 310, acc, 2);
          shXml += pSp(nextId(), `Bwr43_${k}`, cardPrst, sw - 312, y, 270, 92, "FFFFFF", 88, pCol(k + 2), 1.4, null);
          shXml += pSp(nextId(), `Bwrt43_${k}`, "rect", sw - 300, y + 10, 246, 72, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 12.5, color: "222222", align: "ctr" });
          shXml += pLine(nextId(), `Bwlr_${k}`, sw * 0.5 + 66, 310, sw - 312, y + 46, acc, 2);
        }
        shXml += pIcon(nextId, "Bwc43", sw * 0.5, 310, 132, dk2, acc, glyph(2), acc);
      } else if (designId === 44) {
        const cw = (sw - 126) / 4;
        for (let k = 0; k < 4; k++) {
          const cx = 42 + k * (cw + 14), c = pCol(k);
          shXml += pSp(nextId(), `Vp44_${k}`, cardPrst, cx, 134, cw, sh - 182, "FFFFFF", 88, c, 1.3, null);
          shXml += pSp(nextId(), `Vch44_${k}`, "chevron", cx + 8, 144, cw - 16, 44, c, 0, acc, 1, null);
          shXml += pSp(nextId(), `Vht44_${k}`, "rect", cx + 14, 148, cw - 28, 36, null, 0, null, 0, { isBox: true, text: "", font: headFont, sz: 13, color: "FFFFFF", align: "ctr" });
          for (let b = 0; b < 3; b++) {
            const by = 204 + b * 88;
            shXml += pSp(nextId(), `Vb44_${k}_${b}`, "roundRect", cx + 12, by, cw - 24, 74, "F8FAFC", 0, c, 0.9, null);
            shXml += pSp(nextId(), `Vbt44_${k}_${b}`, "rect", cx + 18, by + 6, cw - 36, 62, null, 0, null, 0, { isBox: true, text: "", font: altFont, sz: 11.5, color: "222222", align: "l" });
          }
        }
      } else {
        shXml += pSp(nextId(), "Bn45_0", cardPrst, 42, 130, 380, 186, dk2, 0, acc, 1.5, null);
        shXml += pSp(nextId(), "Bnt45_0", "rect", 58, 142, 348, 162, null, 0, null, 0, { isBox: true, text: "", font: headFont, sz: 17, color: "FFFFFF", align: "l" });
        shXml += pSp(nextId(), "Bn45_1", cardPrst, 438, 130, 230, 186, "FFFFFF", 88, pCol(2), 1.4, null);
        shXml += pSp(nextId(), "Bnt45_1", "rect", 450, 142, 206, 162, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 13, color: "222222", align: "l" });
        shXml += pSp(nextId(), "Bn45_2", cardPrst, 684, 130, sw - 726, 186, pCol(3), 0, acc, 1.4, null);
        shXml += pSp(nextId(), "Bnt45_2", "rect", 698, 142, sw - 754, 162, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 13, color: "FFFFFF", align: "l" });
        shXml += pSp(nextId(), "Bn45_3", cardPrst, 42, 332, 280, 158, "FFFFFF", 88, pCol(1), 1.4, null);
        shXml += pSp(nextId(), "Bnt45_3", "rect", 54, 344, 256, 134, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 13, color: "222222", align: "l" });
        shXml += pSp(nextId(), "Bn45_4", cardPrst, 338, 332, 280, 158, pCol(4), 0, acc, 1.4, null);
        shXml += pSp(nextId(), "Bnt45_4", "rect", 350, 344, 256, 134, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 13, color: "FFFFFF", align: "l" });
        shXml += pSp(nextId(), "Bn45_5", cardPrst, 634, 332, sw - 676, 158, "FFFFFF", 88, acc, 1.4, null);
        shXml += pSp(nextId(), "Bnt45_5", "rect", 648, 344, sw - 704, 134, null, 0, null, 0, { isBox: true, text: "", font: bodyFont, sz: 13, color: "222222", align: "l" });
      }

      slides.push(wrapSlide(shXml, false, 2));
    }

    const masterRel = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout3.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout4.xml"/>
  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
  <Relationship Id="rId6" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/content_hol.jpg"/>
</Relationships>`;

    const masterXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:bg><p:bgPr><a:blipFill dpi="0" rotWithShape="1"><a:blip r:embed="rId6"/><a:stretch><a:fillRect/></a:stretch></a:blipFill><a:effectLst/></p:bgPr></p:bg>
    <p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>${grpSpPrXml}</p:spTree>
  </p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:sldLayoutIdLst>
    <p:sldLayoutId id="2147483649" r:id="rId1"/>
    <p:sldLayoutId id="2147483650" r:id="rId2"/>
    <p:sldLayoutId id="2147483651" r:id="rId3"/>
    <p:sldLayoutId id="2147483652" r:id="rId4"/>
  </p:sldLayoutIdLst>
  <p:txStyles>
    <p:titleStyle><a:lvl1pPr algn="l"><a:defRPr sz="3200"/></a:lvl1pPr></p:titleStyle>
    <p:bodyStyle><a:lvl1pPr algn="l"><a:defRPr sz="1800"/></a:lvl1pPr></p:bodyStyle>
    <p:otherStyle><a:defPPr/></p:otherStyle>
  </p:txStyles>
</p:sldMaster>`;

    const layoutBaseRels = (withCoverImg) => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
  ${withCoverImg ? '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/cover_hol.jpg"/>' : ""}
</Relationships>`;

    const layout1Xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="title" showMasterSp="0">
  <p:cSld name="Title Slide">
    <p:bg><p:bgPr><a:blipFill dpi="0" rotWithShape="1"><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></a:blipFill><a:effectLst/></p:bgPr></p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>${grpSpPrXml}
      <p:sp><p:nvSpPr><p:cNvPr id="2" name="GoldDivider"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="3657600" y="3120000"/><a:ext cx="4876800" cy="31750"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="${acc}"/></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="km-KH"/></a:p></p:txBody></p:sp>
      <p:sp><p:nvSpPr><p:cNvPr id="3" name="Title 1"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="ctrTitle"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="975360" y="1097280"/><a:ext cx="10241280" cy="1851660"/></a:xfrm></p:spPr><p:txBody><a:bodyPr anchor="b"/><a:lstStyle><a:lvl1pPr algn="ctr"><a:defRPr sz="3200"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:cs typeface="Khmer OS Muol Light"/></a:defRPr></a:lvl1pPr></a:lstStyle><a:p><a:endParaRPr lang="km-KH"/></a:p></p:txBody></p:sp>
      <p:sp><p:nvSpPr><p:cNvPr id="4" name="Subtitle 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="subTitle" idx="1"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="1219200" y="3320000"/><a:ext cx="9753600" cy="1371600"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr algn="ctr"><a:defRPr sz="2000"><a:solidFill><a:srgbClr val="${accSoft}"/></a:solidFill><a:cs typeface="Khmer OS Siemreap"/></a:defRPr></a:lvl1pPr></a:lstStyle><a:p><a:endParaRPr lang="km-KH"/></a:p></p:txBody></p:sp>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sldLayout>`;

    const layout2Xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="obj" showMasterSp="1">
  <p:cSld name="Title and Content">
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>${grpSpPrXml}
      <p:sp><p:nvSpPr><p:cNvPr id="2" name="TitleAccentBar"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="406400" y="965200"/><a:ext cx="57150" cy="508000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="${acc}"/></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="km-KH"/></a:p></p:txBody></p:sp>
      <p:sp><p:nvSpPr><p:cNvPr id="3" name="Title 1"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="584200" y="914400"/><a:ext cx="11023600" cy="609600"/></a:xfrm></p:spPr><p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle><a:lvl1pPr algn="l"><a:defRPr sz="2200"><a:solidFill><a:srgbClr val="${titleLt}"/></a:solidFill><a:cs typeface="Khmer OS Muol Light"/></a:defRPr></a:lvl1pPr></a:lstStyle><a:p><a:endParaRPr lang="km-KH"/></a:p></p:txBody></p:sp>
      <p:sp><p:nvSpPr><p:cNvPr id="4" name="Content Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph idx="1"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="558800" y="1625600"/><a:ext cx="11074400" cy="4775200"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr algn="l"><a:defRPr sz="1600"><a:solidFill><a:srgbClr val="222222"/></a:solidFill><a:cs typeface="Khmer OS Siemreap"/></a:defRPr></a:lvl1pPr></a:lstStyle><a:p><a:endParaRPr lang="km-KH"/></a:p></p:txBody></p:sp>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sldLayout>`;

    const layout3Xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="secHead" showMasterSp="0">
  <p:cSld name="Section Header">
    <p:bg><p:bgPr><a:blipFill dpi="0" rotWithShape="1"><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></a:blipFill><a:effectLst/></p:bgPr></p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>${grpSpPrXml}
      <p:sp><p:nvSpPr><p:cNvPr id="2" name="SecRibbon"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="660400" y="1920240"/><a:ext cx="101600" cy="3017520"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="${acc}"/></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="km-KH"/></a:p></p:txBody></p:sp>
      <p:sp><p:nvSpPr><p:cNvPr id="3" name="Title 1"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="990600" y="1920240"/><a:ext cx="10541000" cy="1508760"/></a:xfrm></p:spPr><p:txBody><a:bodyPr anchor="b"/><a:lstStyle><a:lvl1pPr algn="l"><a:defRPr sz="2800"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:cs typeface="Khmer OS Muol Light"/></a:defRPr></a:lvl1pPr></a:lstStyle><a:p><a:endParaRPr lang="km-KH"/></a:p></p:txBody></p:sp>
      <p:sp><p:nvSpPr><p:cNvPr id="4" name="Text Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="990600" y="3566160"/><a:ext cx="10541000" cy="1234440"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr algn="l"><a:defRPr sz="1600"><a:solidFill><a:srgbClr val="${accSoft}"/></a:solidFill><a:cs typeface="Khmer OS Siemreap"/></a:defRPr></a:lvl1pPr></a:lstStyle><a:p><a:endParaRPr lang="km-KH"/></a:p></p:txBody></p:sp>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sldLayout>`;

    const layout4Xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" showMasterSp="1">
  <p:cSld name="Blank"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>${grpSpPrXml}</p:spTree></p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sldLayout>`;

    const themeXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="VthoeurnKhmerHol">
  <a:themeElements>
    <a:clrScheme name="VthoeurnKhmerHol">
      <a:dk1><a:srgbClr val="222222"/></a:dk1>
      <a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="${titleLt}"/></a:dk2>
      <a:lt2><a:srgbClr val="${lt}"/></a:lt2>
      <a:accent1><a:srgbClr val="${dk}"/></a:accent1>
      <a:accent2><a:srgbClr val="${acc}"/></a:accent2>
      <a:accent3><a:srgbClr val="1F8D43"/></a:accent3>
      <a:accent4><a:srgbClr val="0E888A"/></a:accent4>
      <a:accent5><a:srgbClr val="743EB8"/></a:accent5>
      <a:accent6><a:srgbClr val="D12B2B"/></a:accent6>
      <a:hlink><a:srgbClr val="1E6CD4"/></a:hlink>
      <a:folHlink><a:srgbClr val="743EB8"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="VthoeurnKhmerHol">
      <a:majorFont><a:latin typeface="Times New Roman"/><a:ea typeface=""/><a:cs typeface="Khmer OS Muol Light"/></a:majorFont>
      <a:minorFont><a:latin typeface="Times New Roman"/><a:ea typeface=""/><a:cs typeface="Khmer OS Siemreap"/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="VthoeurnKhmerHol"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst><a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme>
  </a:themeElements>
</a:theme>`;

    const entries = [
      { name: "[Content_Types].xml", data: contentTypes },
      { name: "_rels/.rels", data: rootRels },
      { name: "ppt/presentation.xml", data: presXml },
      { name: "ppt/_rels/presentation.xml.rels", data: presRels }
    ];
    for (let sIdx = 1; sIdx <= pageCount; sIdx++) {
      entries.push({ name: `ppt/slides/slide${sIdx}.xml`, data: slides[sIdx - 1].xml });
      entries.push({ name: `ppt/slides/_rels/slide${sIdx}.xml.rels`, data: slides[sIdx - 1].rels });
    }
    entries.push(
      { name: "ppt/slideLayouts/slideLayout1.xml", data: layout1Xml },
      { name: "ppt/slideLayouts/_rels/slideLayout1.xml.rels", data: layoutBaseRels(true) },
      { name: "ppt/slideLayouts/slideLayout2.xml", data: layout2Xml },
      { name: "ppt/slideLayouts/_rels/slideLayout2.xml.rels", data: layoutBaseRels(false) },
      { name: "ppt/slideLayouts/slideLayout3.xml", data: layout3Xml },
      { name: "ppt/slideLayouts/_rels/slideLayout3.xml.rels", data: layoutBaseRels(true) },
      { name: "ppt/slideLayouts/slideLayout4.xml", data: layout4Xml },
      { name: "ppt/slideLayouts/_rels/slideLayout4.xml.rels", data: layoutBaseRels(false) },
      { name: "ppt/slideMasters/slideMaster1.xml", data: masterXml },
      { name: "ppt/slideMasters/_rels/slideMaster1.xml.rels", data: masterRel },
      { name: "ppt/theme/theme1.xml", data: themeXml },
      { name: "ppt/media/cover_hol.jpg", data: covJpg },
      { name: "ppt/media/content_hol.jpg", data: cntJpg }
    );
    const zipBytes = VthoeurnChartEditor.buildZipBytes(entries);
    return VthoeurnChartEditor.bytesToBase64(zipBytes);
  }

  function drawUniversitySeal(ctx, cx, cy, radius, prim, gold) {
    ctx.fillStyle = "#FFFFFF";
    ctx.beginPath(); ctx.arc(cx, cy, radius, 0, Math.PI * 2); ctx.fill();
    ctx.strokeStyle = gold; ctx.lineWidth = radius * 0.11;
    ctx.beginPath(); ctx.arc(cx, cy, radius * 0.94, 0, Math.PI * 2); ctx.stroke();
    ctx.strokeStyle = prim; ctx.lineWidth = radius * 0.04;
    ctx.beginPath(); ctx.arc(cx, cy, radius * 0.72, 0, Math.PI * 2); ctx.stroke();

    ctx.strokeStyle = rgba(gold, 0.55); ctx.lineWidth = radius * 0.04;
    for (let i = -3; i <= 3; i++) {
      const a = -Math.PI / 2 + i * 0.28;
      ctx.beginPath();
      ctx.moveTo(cx, cy - radius * 0.05);
      ctx.lineTo(cx + Math.cos(a) * radius * 0.48, cy - radius * 0.05 + Math.sin(a) * radius * 0.48);
      ctx.stroke();
    }

    ctx.fillStyle = prim; ctx.strokeStyle = gold; ctx.lineWidth = radius * 0.04;
    ctx.beginPath();
    ctx.moveTo(cx, cy + radius * 0.05);
    ctx.lineTo(cx - radius * 0.42, cy - radius * 0.05);
    ctx.lineTo(cx - radius * 0.42, cy + radius * 0.28);
    ctx.lineTo(cx, cy + radius * 0.36);
    ctx.lineTo(cx + radius * 0.42, cy + radius * 0.28);
    ctx.lineTo(cx + radius * 0.42, cy - radius * 0.05);
    ctx.closePath(); ctx.fill(); ctx.stroke();

    ctx.fillStyle = gold;
    ctx.beginPath();
    ctx.ellipse(cx, cy - radius * 0.22, radius * 0.11, radius * 0.14, 0, 0, Math.PI * 2);
    ctx.fill();
  }

  function drawKhmerCrest(ctx, cx, cy, size, gold, darkShadow) {
    ctx.fillStyle = gold;
    ctx.strokeStyle = rgba(darkShadow, 0.65);
    ctx.lineWidth = size * 0.015;
    for (let i = -5; i <= 5; i++) {
      const ang = -Math.PI / 2 + i * 0.16;
      const len = size * (0.48 - Math.abs(i) * 0.03);
      const w = size * 0.032;
      const tipX = cx + Math.cos(ang) * len;
      const tipY = cy + Math.sin(ang) * len;
      const perpX = -Math.sin(ang) * w;
      const perpY = Math.cos(ang) * w;
      ctx.beginPath();
      ctx.moveTo(cx - perpX, cy - perpY);
      ctx.lineTo(tipX, tipY);
      ctx.lineTo(cx + perpX, cy + perpY);
      ctx.closePath(); ctx.fill();
    }
    ctx.beginPath();
    ctx.moveTo(cx - size * 0.24, cy + size * 0.05);
    ctx.lineTo(cx + size * 0.24, cy + size * 0.05);
    ctx.lineTo(cx + size * 0.16, cy + size * 0.22);
    ctx.lineTo(cx - size * 0.16, cy + size * 0.22);
    ctx.closePath(); ctx.fill(); ctx.stroke();

    ctx.fillRect(cx - size * 0.065, cy + size * 0.22, size * 0.13, size * 0.13);
    ctx.beginPath();
    ctx.moveTo(cx - size * 0.14, cy + size * 0.35);
    ctx.lineTo(cx + size * 0.14, cy + size * 0.35);
    ctx.lineTo(cx + size * 0.20, cy + size * 0.44);
    ctx.lineTo(cx - size * 0.20, cy + size * 0.44);
    ctx.closePath(); ctx.fill(); ctx.stroke();

    ctx.fillRect(cx - size * 0.22, cy - size * 0.04, size * 0.44, size * 0.09);
    ctx.strokeRect(cx - size * 0.22, cy - size * 0.04, size * 0.44, size * 0.09);
  }

  function renderCoverBookJpegB64(spec) {
    const w = 992, h = 1403;
    const canvas = document.createElement("canvas");
    canvas.width = w; canvas.height = h;
    const ctx = canvas.getContext("2d");
    const sc = w / 1240;
    ctx.save();
    ctx.scale(sc, sc);
    const cw = 1240, ch = 1754;

    const isDarkCover = (spec.ly === 0 || spec.ly === 4);
    if (isDarkCover) {
      if (spec.tex > 0) paintKbachTextureBackground(ctx, cw, ch, spec.prim, spec.dk, spec.tex, true, true);
      else paintHolBackground(ctx, cw, ch, spec.prim, spec.dk, mixHex(spec.prim, spec.acc, 0.45), spec.pat, true);
      ctx.fillStyle = spec.acc;
      ctx.fillRect(0, 0, 18, ch);
      ctx.fillRect(cw - 18, 0, 18, ch);
      ctx.strokeStyle = rgba(spec.acc, 0.65); ctx.lineWidth = 2.5;
      ctx.strokeRect(36, 36, cw - 72, ch - 72);
      if (spec.ly === 4) {
        ctx.strokeStyle = spec.acc; ctx.lineWidth = 4;
        ctx.beginPath(); ctx.moveTo(60, 180); ctx.bezierCurveTo(cw * 0.25, 40, cw * 0.75, 40, cw - 60, 180); ctx.stroke();
        drawKbachCorner(ctx, 36, 36, 95, 0, spec.acc, spec.dk);
        drawKbachCorner(ctx, cw - 36, 36, 95, 1, spec.acc, spec.dk);
        drawKbachCorner(ctx, cw - 36, ch - 36, 95, 2, spec.acc, spec.dk);
        drawKbachCorner(ctx, 36, ch - 36, 95, 3, spec.acc, spec.dk);
      }
    } else if (spec.ly === 1) {
      if (spec.tex > 0) paintKbachTextureBackground(ctx, cw, ch, spec.paper, mixHex(spec.paper, spec.acc, 0.05), spec.tex, false, true);
      else paintHolBackground(ctx, cw, ch, spec.paper, mixHex(spec.paper, spec.acc, 0.05), spec.prim, spec.pat, false);
      ctx.strokeStyle = spec.prim; ctx.lineWidth = 6; ctx.strokeRect(44, 44, cw - 88, ch - 88);
      ctx.strokeStyle = spec.acc; ctx.lineWidth = 2.5; ctx.strokeRect(58, 58, cw - 116, ch - 116);
      drawKbachCorner(ctx, 58, 58, 105, 0, spec.acc, spec.prim);
      drawKbachCorner(ctx, cw - 58, 58, 105, 1, spec.acc, spec.prim);
      drawKbachCorner(ctx, cw - 58, ch - 58, 105, 2, spec.acc, spec.prim);
      drawKbachCorner(ctx, 58, ch - 58, 105, 3, spec.acc, spec.prim);
    } else if (spec.ly === 2) {
      if (spec.tex > 0) paintKbachTextureBackground(ctx, cw, ch, spec.prim, spec.dk, spec.tex, true, true);
      else paintHolBackground(ctx, cw, ch, spec.prim, spec.dk, spec.acc, spec.pat, true);
      ctx.fillStyle = spec.paper; ctx.fillRect(72, 72, cw - 144, ch - 144);
      ctx.strokeStyle = spec.acc; ctx.lineWidth = 5; ctx.strokeRect(72, 72, cw - 144, ch - 144);
      ctx.strokeStyle = spec.prim; ctx.lineWidth = 2; ctx.strokeRect(86, 86, cw - 172, ch - 172);
      drawKbachCorner(ctx, 86, 86, 84, 0, spec.acc, spec.prim);
      drawKbachCorner(ctx, cw - 86, 86, 84, 1, spec.acc, spec.prim);
      drawKbachCorner(ctx, cw - 86, ch - 86, 84, 2, spec.acc, spec.prim);
      drawKbachCorner(ctx, 86, ch - 86, 84, 3, spec.acc, spec.prim);
    } else if (spec.ly === 3) {
      ctx.fillStyle = spec.paper; ctx.fillRect(0, 0, cw, ch);
      ctx.save(); ctx.beginPath(); ctx.rect(0, 0, 170, ch); ctx.clip();
      if (spec.tex > 0) paintKbachTextureBackground(ctx, cw, ch, spec.prim, spec.dk, spec.tex, true, true);
      else paintHolBackground(ctx, cw, ch, spec.prim, spec.dk, spec.acc, spec.pat, true);
      ctx.restore();
      ctx.fillStyle = spec.acc; ctx.fillRect(170, 0, 12, ch);
      ctx.strokeStyle = rgba(spec.acc, 0.55); ctx.lineWidth = 2; ctx.strokeRect(210, 44, cw - 254, ch - 88);
    } else {
      ctx.fillStyle = spec.paper; ctx.fillRect(0, 0, cw, ch);
      const hdrH = Math.round(ch * 0.32);
      ctx.save(); ctx.beginPath(); ctx.rect(0, 0, cw, hdrH); ctx.clip();
      if (spec.tex > 0) paintKbachTextureBackground(ctx, cw, ch, spec.prim, spec.dk, spec.tex, true, true);
      else paintHolBackground(ctx, cw, ch, spec.prim, spec.dk, spec.acc, spec.pat, true);
      ctx.restore();
      ctx.fillStyle = spec.acc;
      ctx.fillRect(0, hdrH, cw, 10);
      ctx.fillRect(0, ch - 18, cw, 18);
      ctx.strokeStyle = spec.acc; ctx.lineWidth = 2.5; ctx.strokeRect(40, 40, cw - 80, ch - 80);
    }

    const sealX = spec.ly === 3 ? (cw + 170) * 0.5 : cw * 0.5;
    const sealY = spec.motto ? 285 : 230;
    const divY = sealY + 325;
    ctx.strokeStyle = spec.acc; ctx.lineWidth = 3;
    ctx.beginPath(); ctx.moveTo(sealX - 240, divY); ctx.lineTo(sealX - 28, divY); ctx.stroke();
    ctx.beginPath(); ctx.moveTo(sealX + 28, divY); ctx.lineTo(sealX + 240, divY); ctx.stroke();
    ctx.fillStyle = spec.acc;
    ctx.beginPath();
    ctx.moveTo(sealX, divY - 12); ctx.lineTo(sealX + 12, divY);
    ctx.lineTo(sealX, divY + 12); ctx.lineTo(sealX - 12, divY);
    ctx.closePath(); ctx.fill();
    ctx.restore();

    return canvas.toDataURL("image/jpeg", 0.88).split(",")[1];
  }

  function renderCoverLogoPngB64(spec) {
    const sz = 220;
    const canvas = document.createElement("canvas");
    canvas.width = sz; canvas.height = sz;
    const ctx = canvas.getContext("2d");
    drawUniversitySeal(ctx, sz * 0.5, sz * 0.5, sz * 0.44, spec.prim, spec.acc);
    return canvas.toDataURL("image/png").split(",")[1];
  }

  function renderCoverCrestPngB64(spec) {
    const sz = 240;
    const canvas = document.createElement("canvas");
    canvas.width = sz; canvas.height = sz;
    const ctx = canvas.getContext("2d");
    drawKhmerCrest(ctx, sz * 0.5, sz * 0.5, sz * 0.86, spec.acc, spec.dk);
    return canvas.toDataURL("image/png").split(",")[1];
  }

  function makeWordPicAnchor(idNum, name, relId, xEmu, yEmu, cxEmu, cyEmu, behindDoc) {
    const docPrId = 9100 + idNum;
    const picPrId = 9200 + idNum;
    return `<w:r><w:rPr><w:noProof/></w:rPr><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="${251658240 + idNum}" behindDoc="${behindDoc ? 1 : 0}" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>${Math.round(xEmu)}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>${Math.round(yEmu)}</wp:posOffset></wp:positionV><wp:extent cx="${Math.round(cxEmu)}" cy="${Math.round(cyEmu)}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="${docPrId}" name="${escXml(name)}"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="${picPrId}" name="${escXml(name)}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${relId}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${Math.round(cxEmu)}" cy="${Math.round(cyEmu)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;
  }

  function makeWordTextBoxDrawing(idNum, xEmu, yEmu, cxEmu, cyEmu, parasXml) {
    const docPrId = 9300 + idNum;
    return `<w:r><w:rPr><w:noProof/></w:rPr><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="${251659000 + idNum}" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>${Math.round(xEmu)}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>${Math.round(yEmu)}</wp:posOffset></wp:positionV><wp:extent cx="${Math.round(cxEmu)}" cy="${Math.round(cyEmu)}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="${docPrId}" name="VTHOEURN_COVER_TXT_${idNum}"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${Math.round(cxEmu)}" cy="${Math.round(cyEmu)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></wps:spPr><wps:txbx><w:txbxContent>${parasXml}</w:txbxContent></wps:txbx><wps:bodyPr rot="0" vert="horz" wrap="square" lIns="25400" tIns="12700" rIns="25400" bIns="12700" anchor="t"/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;
  }

  function makeWPara(runsXml, spaceAfterTwips, jcVal) {
    return `<w:p><w:pPr><w:spacing w:before="0" w:after="${spaceAfterTwips != null ? spaceAfterTwips : 40}" w:line="260" w:lineRule="auto"/><w:jc w:val="${jcVal || "center"}"/></w:pPr>${runsXml}</w:p>`;
  }

  function makeWRun(text, fontName, szHalfPt, hexColor, bold) {
    const col = hexColor.replace("#", "");
    return `<w:r><w:rPr><w:rFonts w:ascii="${escXml(fontName)}" w:hAnsi="${escXml(fontName)}" w:cs="${escXml(fontName)}" w:eastAsia="${escXml(fontName)}"/><w:color w:val="${col}"/>${bold ? "<w:b/><w:bCs/>" : ""}<w:sz w:val="${szHalfPt}"/><w:szCs w:val="${szHalfPt}"/><w:noProof/></w:rPr><w:t xml:space="preserve">${escXml(text)}</w:t></w:r>`;
  }

  function makeWordShapeAnchor(idNum, name, xPt, yPt, wPt, hPt, fillHex, lineHex, linePt, custGeomXml, parasXml, zOrderOffset, vAnchor, gradStops) {
    const docPrId = 9400 + idNum;
    const xEmu = Math.round(xPt * 12700);
    const yEmu = Math.round(yPt * 12700);
    const cxEmu = Math.max(12700, Math.round(wPt * 12700));
    const cyEmu = Math.max(6350, Math.round(hPt * 12700));
    let fillXml = `<a:noFill/>`;
    if (gradStops && gradStops.length >= 2) {
      const stopsXml = gradStops.map(([pos, hex]) => `<a:gs pos="${pos}"><a:srgbClr val="${hex.replace("#", "")}"/></a:gs>`).join("");
      fillXml = `<a:gradFill><a:gsLst>${stopsXml}</a:gsLst><a:lin ang="5400000" scaled="1"/></a:gradFill>`;
    } else if (fillHex) {
      fillXml = `<a:solidFill><a:srgbClr val="${fillHex.replace("#", "")}"/></a:solidFill>`;
    }
    const lnXml = lineHex ? `<a:ln w="${Math.round((linePt || 0.75) * 12700)}"><a:solidFill><a:srgbClr val="${lineHex.replace("#", "")}"/></a:solidFill></a:ln>` : `<a:ln><a:noFill/></a:ln>`;
    const geomXml = custGeomXml || `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>`;
    const txbxXml = parasXml ? `<wps:txbx><w:txbxContent>${parasXml}</w:txbxContent></wps:txbx>` : "";
    const isTx = !!(parasXml && !fillHex && !(gradStops && gradStops.length));
    return `<w:r><w:rPr><w:noProof/></w:rPr><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="${251658240 + (zOrderOffset || idNum)}" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>${xEmu}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>${yEmu}</wp:posOffset></wp:positionV><wp:extent cx="${cxEmu}" cy="${cyEmu}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="${docPrId}" name="${escXml(name)}"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr${isTx ? ' txBox="1"' : ""}/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cxEmu}" cy="${cyEmu}"/></a:xfrm>${geomXml}${fillXml}${lnXml}</wps:spPr>${txbxXml}<wps:bodyPr rot="0" vert="horz" wrap="square" lIns="12700" tIns="6350" rIns="12700" bIns="6350" anchor="${vAnchor || "t"}"/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;
  }

  function buildUmeSinglePageDrawingsXml(layoutNum, idBase, namePrefix) {
    const pt = (v) => Math.round(v * 12700);
    let items = "";
    if (layoutNum === 9) {
      // Official UME Bachelor's Degree Page 1 (Burnt Brown #993400 Left + Warm Peach #FFCB99 Right + Bright Cyan #00CCFF Wave + Yellow #F9FF05 Bar)
      items += makeWordShapeAnchor(idBase + 1, namePrefix + "PEACH_BG", 390, 0, 205.3, 841.9, "#FFCB99", null, 0, null, null, 10, "t");
      const curveGeomB = `<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="1000" b="1000"/><a:pathLst><a:path w="1000" h="1000"><a:moveTo><a:pt x="0" y="0"/></a:moveTo><a:lnTo><a:pt x="295" y="0"/></a:lnTo><a:cubicBezTo><a:pt x="705" y="154"/><a:pt x="995" y="404"/><a:pt x="978" y="641"/></a:cubicBezTo><a:cubicBezTo><a:pt x="955" y="815"/><a:pt x="818" y="941"/><a:pt x="648" y="1000"/></a:cubicBezTo><a:lnTo><a:pt x="0" y="1000"/></a:lnTo><a:close/></a:path></a:pathLst></a:custGeom>`;
      items += makeWordShapeAnchor(idBase + 2, namePrefix + "CURVE_CYAN", 390, 0, 176, 841.9, "#00CCFF", null, 0, curveGeomB, null, 20, "t");
      items += makeWordShapeAnchor(idBase + 3, namePrefix + "BROWN_PANEL", 0, 0, 396, 841.9, "#993400", null, 0, null, null, 30, "t");
      items += makeWordShapeAnchor(idBase + 4, namePrefix + "LINE_TOP", 232, 64, 92, 1.8, "#FFFFFF", null, 0, null, null, 40);
      items += makeWordShapeAnchor(idBase + 5, namePrefix + "LINE_YELLOW", 0, 346, 396, 6.0, "#F9FF05", null, 0, null, null, 50);

      items += makeWordPicAnchor(idBase + 80, namePrefix + "LOGO_UME", "rIdUme", pt(142), pt(174), pt(112), pt(112), false);
      items += makeWordPicAnchor(idBase + 81, namePrefix + "LOGO_MOEYS", "rIdMoeys", pt(460), pt(64), pt(74), pt(100), false);

      items += makeWordShapeAnchor(idBase + 12, namePrefix + "TXT_MOTTO", 156, 12, 240, 52, null, null, 0, null,
        makeWPara(makeWRun("ព្រះរាជាណាចក្រកម្ពុជា", "Khmer OS Muol Light", 21, "#FFFFFF", false), 15, "center") +
        makeWPara(makeWRun("ជាតិ សាសនា ព្រះមហាក្សត្រ", "Khmer OS Muol Light", 21, "#FFFFFF", false), 0, "center"), 100);
      items += makeWordShapeAnchor(idBase + 13, namePrefix + "TXT_UNI", 4, 288, 388, 56, null, null, 0, null,
        makeWPara(makeWRun("សាកលវិទ្យាល័យគ្រប់គ្រង និងសេដ្ឋកិច្ច", "Khmer OS Muol Light", 23, "#FFFFFF", false), 15, "center") +
        makeWPara(makeWRun("មហាវិទ្យាល័យគ្រប់គ្រងពាណិជ្ជកម្មនិងទេសចរណ៍", "Khmer OS Muol Light", 19, "#FFFFFF", false), 0, "center"), 110);
      items += makeWordShapeAnchor(idBase + 14, namePrefix + "TXT_TITLE", 4, 452, 388, 140, null, null, 0, null,
        makeWPara(makeWRun("ចំណងជើងប្រធានបទ ", "Khmer OS Muol Light", 27, "#FFFFFF", false) + makeWRun("(Khmer OS Muol Light=16)", "Khmer OS Siemreap", 20, "#FFFFFF", false), 60, "center") +
        makeWPara(makeWRun("(ចំណងជើងជាភាសាអង់គ្លេសត្រូវតូចជាងភាសាខ្មែរបើសិនមាន)", "Khmer OS Siemreap", 21, "#FFFFFF", false), 60, "center") +
        makeWPara(makeWRun("(Times New Roman = 16)", "Times New Roman", 27, "#FFFFFF", false), 0, "center"), 120);
      items += makeWordShapeAnchor(idBase + 15, namePrefix + "TXT_STUDENT", 14, 682, 374, 148, null, null, 0, null,
        makeWPara(makeWRun("រៀបរៀង និងចងក្រងដោយ (Khmer OS Siemreap =12)", "Khmer OS Siemreap", 21, "#FFFFFF", false), 20, "left") +
        makeWPara(makeWRun("១-និស្សិត.................................", "Khmer OS Siemreap", 21, "#FFFFFF", false), 15, "left") +
        makeWPara(makeWRun("២-និស្សិត.................................", "Khmer OS Siemreap", 21, "#FFFFFF", false), 15, "left") +
        makeWPara(makeWRun("៣-និស្សិត.................................", "Khmer OS Siemreap", 21, "#FFFFFF", false), 15, "left") +
        makeWPara(makeWRun("៤-និស្សិត.................................", "Khmer OS Siemreap", 21, "#FFFFFF", false), 15, "left") +
        makeWPara(makeWRun("៥-និស្សិត.................................", "Khmer OS Siemreap", 21, "#FFFFFF", false), 0, "left"), 130);

      items += makeWordShapeAnchor(idBase + 16, namePrefix + "TXT_MOEYS", 394, 178, 200, 44, null, null, 0, null,
        makeWPara(makeWRun("ក្រសួងអប់រំ យុវជន និងកីឡា", "Khmer OS Muol Light", 20, "#0E1A80", false), 0, "center"), 140);
      items += makeWordShapeAnchor(idBase + 17, namePrefix + "TXT_REPORT", 394, 368, 198, 94, null, null, 0, null,
        makeWPara(makeWRun("របាយការណ៍ស្រាវជ្រាវបញ្ចប់", "Khmer OS Muol Light", 18, "#FFFFFF", false), 15, "center") +
        makeWPara(makeWRun("ការសិក្សាថ្នាក់បរិញ្ញាបត្រ", "Khmer OS Muol Light", 18, "#FFFFFF", false), 15, "center") +
        makeWPara(makeWRun("គ្រប់គ្រងពាណិជ្ជកម្ម", "Khmer OS Muol Light", 18, "#FFFFFF", false), 0, "center"), 150);
      items += makeWordShapeAnchor(idBase + 18, namePrefix + "TXT_MAJOR", 400, 504, 162, 62, null, null, 0, null,
        makeWPara(makeWRun("ឯកទេស", "Khmer OS Muol Light", 20, "#FFFFFF", false), 15, "center") +
        makeWPara(makeWRun("គ្រប់គ្រង", "Khmer OS Muol Light", 20, "#FFFFFF", false), 0, "center"), 160);
      items += makeWordShapeAnchor(idBase + 19, namePrefix + "TXT_ADVISOR", 396, 614, 174, 68, null, null, 0, null,
        makeWPara(makeWRun("សាស្ត្រាចារ្យណែនាំ", "Khmer OS Muol Light", 20, "#0E1A80", false), 30, "center") +
        makeWPara(makeWRun("...................................", "Khmer OS Siemreap", 19, "#0E1A80", false), 0, "center"), 170);
      items += makeWordShapeAnchor(idBase + 20, namePrefix + "TXT_YEAR", 386, 768, 140, 62, null, null, 0, null,
        makeWPara(makeWRun("ឆ្នាំសិក្សា", "Khmer OS Muol Light", 20, "#FFFFFF", false), 15, "center") +
        makeWPara(makeWRun("២០២៣-២០២៦", "Khmer OS Muol Light", 20, "#FFFFFF", false), 0, "center"), 180);
    } else if (layoutNum === 10) {
      // Official UME Bachelor's Degree Page 2 (Pure White A4 + Navy #1E2278 + Red Bar #E90B0A + Solid Crimson #C00000 Major Box + 5 Students)
      items += makeWordShapeAnchor(idBase + 2, namePrefix + "LINE_MOTTO", 244, 72, 108, 1.3, "#1E2278", null, 0, null, null, 20);
      items += makeWordShapeAnchor(idBase + 3, namePrefix + "LINE_RED_L", 24, 332, 326, 3.0, "#E90B0A", null, 0, null, null, 30);
      items += makeWordShapeAnchor(idBase + 4, namePrefix + "LINE_RED_R", 414, 244, 88, 2.0, "#E90B0A", null, 0, null, null, 40);
      items += makeWordShapeAnchor(idBase + 5, namePrefix + "BOX_MAJOR", 378, 548, 182, 54, "#C00000", null, 0, null,
        makeWPara(makeWRun("ឯកទេស", "Khmer OS Muol Light", 20, "#FFFFFF", false), 15, "center") +
        makeWPara(makeWRun("គ្រប់គ្រង", "Khmer OS Muol Light", 20, "#FFFFFF", false), 0, "center"), 50, "ctr");

      items += makeWordPicAnchor(idBase + 80, namePrefix + "LOGO_UME", "rIdUme", pt(122), pt(154), pt(114), pt(114), false);
      items += makeWordPicAnchor(idBase + 81, namePrefix + "LOGO_MOEYS", "rIdMoeys", pt(418), pt(102), pt(76), pt(102), false);

      items += makeWordShapeAnchor(idBase + 12, namePrefix + "TXT_MOTTO", 136, 14, 324, 56, null, null, 0, null,
        makeWPara(makeWRun("ព្រះរាជាណាចក្រកម្ពុជា", "Khmer OS Muol Light", 22, "#1E2278", false), 15, "center") +
        makeWPara(makeWRun("ជាតិ សាសនា ព្រះមហាក្សត្រ", "Khmer OS Muol Light", 22, "#1E2278", false), 0, "center"), 100);
      items += makeWordShapeAnchor(idBase + 13, namePrefix + "TXT_UNI", 8, 272, 356, 56, null, null, 0, null,
        makeWPara(makeWRun("សាកលវិទ្យាល័យគ្រប់គ្រង និងសេដ្ឋកិច្ច", "Khmer OS Muol Light", 22, "#1E2278", false), 15, "center") +
        makeWPara(makeWRun("មហាវិទ្យាល័យគ្រប់គ្រងពាណិជ្ជកម្ម និងទេសចរណ៍", "Khmer OS Muol Light", 18, "#1E2278", false), 0, "center"), 110);
      items += makeWordShapeAnchor(idBase + 14, namePrefix + "TXT_MOEYS", 342, 208, 232, 34, null, null, 0, null,
        makeWPara(makeWRun("ក្រសួងអប់រំ យុវជន និងកីឡា", "Khmer OS Muol Light", 20, "#1E2278", false), 0, "center"), 120);
      items += makeWordShapeAnchor(idBase + 15, namePrefix + "TXT_REPORT", 344, 362, 230, 56, null, null, 0, null,
        makeWPara(makeWRun("របាយការណ៍ស្រាវជ្រាវបញ្ចប់", "Khmer OS Muol Light", 19, "#1E2278", false), 15, "center") +
        makeWPara(makeWRun("ការសិក្សាថ្នាក់បរិញ្ញាបត្រ", "Khmer OS Muol Light", 19, "#1E2278", false), 0, "center"), 130);
      items += makeWordShapeAnchor(idBase + 16, namePrefix + "TXT_TITLE", 14, 434, 566, 110, null, null, 0, null,
        makeWPara(makeWRun("ចំណងជើងប្រធានបទ ", "Khmer OS Muol Light", 28, "#1E2278", false) + makeWRun("(Khmer OS Muol Light=16)", "Khmer OS Siemreap", 22, "#1E2278", false), 55, "center") +
        makeWPara(makeWRun("(ចំណងជើងជាភាសាអង់គ្លេសត្រូវតូចជាងភាសាខ្មែរបើសិនមាន)", "Khmer OS Siemreap", 23, "#1E2278", false), 55, "center") +
        makeWPara(makeWRun("(Times New Roman = 16)", "Times New Roman", 28, "#1E2278", false), 0, "center"), 140);
      items += makeWordShapeAnchor(idBase + 17, namePrefix + "TXT_STUDENT", 14, 622, 348, 152, null, null, 0, null,
        makeWPara(makeWRun("រៀបរៀង និងចងក្រងដោយ (Khmer OS Siemreap =12)", "Khmer OS Siemreap", 21, "#1E2278", false), 20, "left") +
        makeWPara(makeWRun("១. និស្សិត................... → (Khmer OS Siemreap =12)", "Khmer OS Siemreap", 21, "#000000", false), 15, "left") +
        makeWPara(makeWRun("២. និស្សិត...................", "Khmer OS Siemreap", 21, "#000000", false), 15, "left") +
        makeWPara(makeWRun("៣. និស្សិត...................", "Khmer OS Siemreap", 21, "#000000", false), 15, "left") +
        makeWPara(makeWRun("៤. និស្សិត...................", "Khmer OS Siemreap", 21, "#000000", false), 15, "left") +
        makeWPara(makeWRun("៥. និស្សិត...................", "Khmer OS Siemreap", 21, "#000000", false), 0, "left"), 150);
      items += makeWordShapeAnchor(idBase + 18, namePrefix + "TXT_ADVISOR", 364, 650, 214, 114, null, null, 0, null,
        makeWPara(makeWRun("សាស្ត្រាចារ្យដឹកនាំ", "Khmer OS Siemreap", 22, "#000000", false), 15, "center") +
        makeWPara(makeWRun("(Khmer OS Siemreap =12)", "Khmer OS Siemreap", 18, "#334155", false), 30, "center") +
        makeWPara(makeWRun("ឈ្មោះសាស្ត្រាចារ្យ", "Khmer OS Muol Light", 20, "#000000", false), 15, "center") +
        makeWPara(makeWRun("(Khmer OS Muol Light=11)", "Khmer OS Siemreap", 18, "#334155", false), 0, "center"), 160);
      items += makeWordShapeAnchor(idBase + 19, namePrefix + "TXT_YEAR", 136, 772, 324, 56, null, null, 0, null,
        makeWPara(makeWRun("ឆ្នាំសិក្សា ២០២៣-២០២៦", "Khmer OS Muol Light", 20, "#000000", false), 15, "center") +
        makeWPara(makeWRun("(Khmer OS Muol Light=11)", "Khmer OS Siemreap", 18, "#334155", false), 0, "center"), 170);
    } else if (layoutNum === 6) {
      // Page 1 Outer Cover: Official Solid UME Design (Deep Cobalt #31379B Left + Warm Peach #F5CCA8 Right + Bright Cyan #08C4FF Curve + Yellow #F0EC00 Bar)
      items += makeWordShapeAnchor(idBase + 1, namePrefix + "PEACH_BG", 386, 0, 209.3, 841.9, "#F5CCA8", null, 0, null, null, 10, "t");
      const curveGeom = `<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="1000" b="1000"/><a:pathLst><a:path w="1000" h="1000"><a:moveTo><a:pt x="0" y="0"/></a:moveTo><a:lnTo><a:pt x="135" y="0"/></a:lnTo><a:cubicBezTo><a:pt x="620" y="180"/><a:pt x="980" y="420"/><a:pt x="960" y="640"/></a:cubicBezTo><a:cubicBezTo><a:pt x="945" y="810"/><a:pt x="760" y="940"/><a:pt x="515" y="1000"/></a:cubicBezTo><a:lnTo><a:pt x="0" y="1000"/></a:lnTo><a:close/></a:path></a:pathLst></a:custGeom>`;
      items += makeWordShapeAnchor(idBase + 2, namePrefix + "CURVE_CYAN", 386, 0, 176, 841.9, "#08C4FF", null, 0, curveGeom, null, 20, "t");
      items += makeWordShapeAnchor(idBase + 3, namePrefix + "NAVY_PANEL", 0, 0, 392, 841.9, "#31379B", null, 0, null, null, 30, "t");
      items += makeWordShapeAnchor(idBase + 4, namePrefix + "LINE_TOP", 210, 68, 96, 2.4, "#FFFFFF", null, 0, null, null, 40);
      items += makeWordShapeAnchor(idBase + 5, namePrefix + "LINE_YELLOW", 0, 326, 392, 6.5, "#F0EC00", null, 0, null, null, 50);

      items += makeWordPicAnchor(idBase + 80, namePrefix + "LOGO_UME", "rIdUme", pt(136), pt(136), pt(118), pt(118), false);
      items += makeWordPicAnchor(idBase + 81, namePrefix + "LOGO_MOEYS", "rIdMoeys", pt(456), pt(54), pt(76), pt(104), false);

      items += makeWordShapeAnchor(idBase + 12, namePrefix + "TXT_MOTTO", 116, 10, 270, 58, null, null, 0, null,
        makeWPara(makeWRun("ព្រះរាជាណាចក្រកម្ពុជា", "Khmer OS Muol Light", 23, "#FFFFFF", false), 15, "center") +
        makeWPara(makeWRun("ជាតិ សាសនា ព្រះមហាក្សត្រ", "Khmer OS Muol Light", 23, "#FFFFFF", false), 0, "center"), 100);
      items += makeWordShapeAnchor(idBase + 13, namePrefix + "TXT_UNI", 6, 256, 380, 66, null, null, 0, null,
        makeWPara(makeWRun("សាកលវិទ្យាល័យគ្រប់គ្រង និងសេដ្ឋកិច្ច", "Khmer OS Muol Light", 26, "#FFFFFF", false), 20, "center") +
        makeWPara(makeWRun("មហាវិទ្យាល័យគ្រប់គ្រងពាណិជ្ជកម្មនិងទេសចរណ៍", "Khmer OS Muol Light", 21, "#FFFFFF", false), 0, "center"), 110);
      items += makeWordShapeAnchor(idBase + 14, namePrefix + "TXT_TITLE", 6, 424, 380, 168, null, null, 0, null,
        makeWPara(makeWRun("ចំណងជើងប្រធានបទ ", "Khmer OS Muol Light", 30, "#FFFFFF", false) + makeWRun("(Khmer OS Muol Light=16)", "Khmer OS Siemreap", 22, "#FFFFFF", false), 60, "center") +
        makeWPara(makeWRun("(ចំណងជើងជាភាសាអង់គ្លេសត្រូវតូចជាងភាសាខ្មែរបើសិនមាន)", "Khmer OS Siemreap", 22, "#FFFFFF", false), 60, "center") +
        makeWPara(makeWRun("(Times New Roman = 16)", "Times New Roman", 32, "#FFFFFF", false), 0, "center"), 120);
      items += makeWordShapeAnchor(idBase + 15, namePrefix + "TXT_STUDENT", 14, 664, 368, 84, null, null, 0, null,
        makeWPara(makeWRun("រៀបរៀង និងចងក្រងដោយ (Khmer OS Siemreap =12)", "Khmer OS Siemreap", 22, "#FFFFFF", false), 50, "left") +
        makeWPara(makeWRun("និស្សិត...........................................", "Khmer OS Siemreap", 22, "#FFFFFF", false), 0, "left"), 130);

      items += makeWordShapeAnchor(idBase + 16, namePrefix + "TXT_MOEYS", 392, 162, 200, 44, null, null, 0, null,
        makeWPara(makeWRun("ក្រសួងអប់រំ យុវជន និងកីឡា", "Khmer OS Muol Light", 22, "#1F2A88", false), 0, "center"), 140);
      items += makeWordShapeAnchor(idBase + 17, namePrefix + "TXT_REPORT", 392, 338, 186, 102, null, null, 0, null,
        makeWPara(makeWRun("របាយការណ៍ស្រាវជ្រាវបញ្ចប់ការ", "Khmer OS Muol Light", 20, "#FFFFFF", false), 15, "center") +
        makeWPara(makeWRun("សិក្សាថ្នាក់បរិញ្ញាបត្រជាន់ខ្ពស់", "Khmer OS Muol Light", 20, "#FFFFFF", false), 15, "center") +
        makeWPara(makeWRun("គ្រប់គ្រងពាណិជ្ជកម្ម", "Khmer OS Muol Light", 20, "#FFFFFF", false), 0, "center"), 150);
      items += makeWordShapeAnchor(idBase + 18, namePrefix + "TXT_MAJOR", 396, 482, 162, 72, null, null, 0, null,
        makeWPara(makeWRun("ឯកទេស", "Khmer OS Muol Light", 22, "#FFFFFF", false), 20, "center") +
        makeWPara(makeWRun("គ្រប់គ្រង", "Khmer OS Muol Light", 22, "#FFFFFF", false), 0, "center"), 160);
      items += makeWordShapeAnchor(idBase + 19, namePrefix + "TXT_ADVISOR", 392, 592, 170, 78, null, null, 0, null,
        makeWPara(makeWRun("សាស្ត្រាចារ្យណែនាំ", "Khmer OS Muol Light", 22, "#1F2A88", false), 40, "center") +
        makeWPara(makeWRun("...................................", "Khmer OS Siemreap", 20, "#1F2A88", false), 0, "center"), 170);
      items += makeWordShapeAnchor(idBase + 20, namePrefix + "TXT_YEAR", 388, 754, 156, 68, null, null, 0, null,
        makeWPara(makeWRun("ឆ្នាំសិក្សា", "Khmer OS Muol Light", 22, "#FFFFFF", false), 15, "center") +
        makeWPara(makeWRun("២០....-២០....", "Khmer OS Muol Light", 22, "#FFFFFF", false), 0, "center"), 180);
    } else {
      // Page 2 Inner Cover: Crisp Official Pure White A4 + Navy #2B3595 Text + Solid Red #D41B1E Bars + Solid Crimson #B80000 Major Box
      items += makeWordShapeAnchor(idBase + 2, namePrefix + "LINE_MOTTO", 244, 72, 108, 1.8, "#2B3595", null, 0, null, null, 20);
      items += makeWordShapeAnchor(idBase + 3, namePrefix + "LINE_RED_L", 22, 326, 328, 3.5, "#D41B1E", null, 0, null, null, 30);
      items += makeWordShapeAnchor(idBase + 4, namePrefix + "LINE_RED_R", 412, 244, 88, 2.4, "#D41B1E", null, 0, null, null, 40);
      items += makeWordShapeAnchor(idBase + 5, namePrefix + "BOX_MAJOR", 374, 542, 182, 68, "#B80000", null, 0, null,
        makeWPara(makeWRun("ឯកទេស", "Khmer OS Muol Light", 22, "#FFFFFF", false), 15, "center") +
        makeWPara(makeWRun("គ្រប់គ្រង", "Khmer OS Muol Light", 22, "#FFFFFF", false), 0, "center"), 50, "ctr");

      items += makeWordPicAnchor(idBase + 80, namePrefix + "LOGO_UME", "rIdUme", pt(122), pt(136), pt(118), pt(118), false);
      items += makeWordPicAnchor(idBase + 81, namePrefix + "LOGO_MOEYS", "rIdMoeys", pt(418), pt(96), pt(78), pt(106), false);

      items += makeWordShapeAnchor(idBase + 12, namePrefix + "TXT_MOTTO", 136, 10, 324, 62, null, null, 0, null,
        makeWPara(makeWRun("ព្រះរាជាណាចក្រកម្ពុជា", "Khmer OS Muol Light", 24, "#2B3595", false), 15, "center") +
        makeWPara(makeWRun("ជាតិ សាសនា ព្រះមហាក្សត្រ", "Khmer OS Muol Light", 24, "#2B3595", false), 0, "center"), 100);
      items += makeWordShapeAnchor(idBase + 13, namePrefix + "TXT_UNI", 10, 256, 352, 68, null, null, 0, null,
        makeWPara(makeWRun("សាកលវិទ្យាល័យគ្រប់គ្រង និងសេដ្ឋកិច្ច", "Khmer OS Muol Light", 26, "#2B3595", false), 15, "center") +
        makeWPara(makeWRun("មហាវិទ្យាល័យគ្រប់គ្រងពាណិជ្ជកម្ម និងទេសចរណ៍", "Khmer OS Muol Light", 21, "#2B3595", false), 0, "center"), 110);
      items += makeWordShapeAnchor(idBase + 14, namePrefix + "TXT_MOEYS", 344, 206, 226, 38, null, null, 0, null,
        makeWPara(makeWRun("ក្រសួងអប់រំ យុវជន និងកីឡា", "Khmer OS Muol Light", 22, "#2B3595", false), 0, "center"), 120);
      items += makeWordShapeAnchor(idBase + 15, namePrefix + "TXT_REPORT", 342, 354, 230, 72, null, null, 0, null,
        makeWPara(makeWRun("របាយការណ៍ស្រាវជ្រាវបញ្ចប់ការ", "Khmer OS Muol Light", 21, "#2B3595", false), 15, "center") +
        makeWPara(makeWRun("សិក្សាថ្នាក់បរិញ្ញាបត្រជាន់ខ្ពស់", "Khmer OS Muol Light", 21, "#2B3595", false), 0, "center"), 130);
      items += makeWordShapeAnchor(idBase + 16, namePrefix + "TXT_TITLE", 18, 428, 560, 118, null, null, 0, null,
        makeWPara(makeWRun("ចំណងជើងប្រធានបទ ", "Khmer OS Muol Light", 30, "#2B3595", false) + makeWRun("(Khmer OS Muol Light=16)", "Khmer OS Siemreap", 22, "#2B3595", false), 55, "center") +
        makeWPara(makeWRun("(ចំណងជើងជាភាសាអង់គ្លេសត្រូវតូចជាងភាសាខ្មែរ)", "Khmer OS Siemreap", 22, "#2B3595", false), 55, "center") +
        makeWPara(makeWRun("(Times New Roman = 16)", "Times New Roman", 32, "#2B3595", false), 0, "center"), 140);
      items += makeWordShapeAnchor(idBase + 17, namePrefix + "TXT_STUDENT", 14, 624, 350, 88, null, null, 0, null,
        makeWPara(makeWRun("រៀបរៀង និងចងក្រងដោយ (Khmer OS Siemreap =12)", "Khmer OS Siemreap", 22, "#1E293B", false), 50, "left") +
        makeWPara(makeWRun("និស្សិត.................. (Khmer OS Siemreap =12)", "Khmer OS Siemreap", 22, "#1E293B", false), 0, "left"), 150);
      items += makeWordShapeAnchor(idBase + 18, namePrefix + "TXT_ADVISOR", 364, 634, 214, 120, null, null, 0, null,
        makeWPara(makeWRun("សាស្ត្រាចារ្យដឹកនាំ", "Khmer OS Siemreap", 24, "#1E293B", false), 15, "center") +
        makeWPara(makeWRun("(Khmer OS Siemreap =12)", "Khmer OS Siemreap", 20, "#334155", false), 35, "center") +
        makeWPara(makeWRun("ឈ្មោះសាស្ត្រាចារ្យ", "Khmer OS Muol Light", 22, "#1E293B", false), 15, "center") +
        makeWPara(makeWRun("(Khmer OS Muol Light=11)", "Khmer OS Siemreap", 19, "#334155", false), 0, "center"), 160);
      items += makeWordShapeAnchor(idBase + 19, namePrefix + "TXT_YEAR", 136, 754, 324, 68, null, null, 0, null,
        makeWPara(makeWRun("ឆ្នាំសិក្សា ២០២៣-២០២៦", "Khmer OS Muol Light", 22, "#000000", false), 15, "center") +
        makeWPara(makeWRun("(Khmer OS Muol Light=11)", "Khmer OS Siemreap", 19, "#334155", false), 0, "center"), 170);
    }
    return items;
  }

  const COVER_A4_SECTPR_XML =
    `<w:sectPr><w:type w:val="nextPage"/><w:pgSz w:w="11906" w:h="16838" w:orient="portrait" w:code="9"/><w:pgMar w:top="1417" w:right="1134" w:bottom="1417" w:left="1701" w:header="709" w:footer="709" w:gutter="0"/></w:sectPr>`;
  const COVER_A4_FINAL_SECTPR_XML =
    `<w:sectPr><w:pgSz w:w="11906" w:h="16838" w:orient="portrait" w:code="9"/><w:pgMar w:top="1417" w:right="1134" w:bottom="1417" w:left="1701" w:header="709" w:footer="709" w:gutter="0"/></w:sectPr>`;
  // Real Next-Page A4 Section Break between Cover Page 1 and Cover Page 2 -> 100% IMPOSSIBLE for Mac Word to overlap them on the same page!
  const COVER_HARD_PAGE_BREAK_XML =
    `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/>${COVER_A4_SECTPR_XML}</w:pPr></w:p>`;

  function buildUmePageBlockXml(layoutNum, _wrapInSdt) {
    // Plain paragraph (no <w:sdt>) so Mac Word NEVER re-anchors Cover 1 & Cover 2 onto the same page!
    if (layoutNum === 7 || layoutNum === 10) {
      return `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/></w:pPr>${buildUmeSinglePageDrawingsXml(layoutNum, 200, "VTHOEURN_COVER_P2_")}</w:p>`;
    }
    return `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/></w:pPr>${buildUmeSinglePageDrawingsXml(layoutNum, 100, "VTHOEURN_COVER_P1_")}</w:p>`;
  }

  function wrapUmeCoverFlatOpc(bodyContent, spec, extraMedia, includeFinalA4SectPr) {
    const logos = global.VthoeurnUmeLogos || {};
    const umeB64 = logos.umePngB64 || renderCoverLogoPngB64(spec || COVER_BY_ID["cb_71"]);
    const moeysB64 = logos.moeysPngB64 || renderCoverCrestPngB64(spec || COVER_BY_ID["cb_71"]);
    const extraRels = (extraMedia && extraMedia.relsXml) ? extraMedia.relsXml : "";
    const extraParts = (extraMedia && extraMedia.partsXml) ? extraMedia.partsXml : "";
    const innerBody = includeFinalA4SectPr ? (bodyContent + COVER_A4_FINAL_SECTPR_XML) : bodyContent;

    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">
  <pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">
    <pkg:xmlData>
      <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
        <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
      </Relationships>
    </pkg:xmlData>
  </pkg:part>
  <pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">
    <pkg:xmlData>
      <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
        <w:body>${innerBody}</w:body>
      </w:document>
    </pkg:xmlData>
  </pkg:part>
  <pkg:part pkg:name="/word/_rels/document.xml.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">
    <pkg:xmlData>
      <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
        <Relationship Id="rIdUme" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/ume_logo.png"/>
        <Relationship Id="rIdMoeys" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/moeys_logo.png"/>${extraRels}
      </Relationships>
    </pkg:xmlData>
  </pkg:part>
  <pkg:part pkg:name="/word/media/ume_logo.png" pkg:contentType="image/png">
    <pkg:binaryData>${umeB64}</pkg:binaryData>
  </pkg:part>
  <pkg:part pkg:name="/word/media/moeys_logo.png" pkg:contentType="image/png">
    <pkg:binaryData>${moeysB64}</pkg:binaryData>
  </pkg:part>${extraParts}
</pkg:package>`;
  }

  function buildUmeEditableCoverOoxml(spec, wrapInSdt) {
    let bodyContent = "";
    if (spec.ly === 11) {
      bodyContent = buildUmePageBlockXml(9, wrapInSdt) + COVER_HARD_PAGE_BREAK_XML + buildUmePageBlockXml(10, wrapInSdt);
    } else if (spec.ly === 8) {
      // 1-Click Full 2-Page UME Cover Set: Page 1 Outer Color Cover + explicit hard section break + Page 2 Inner White Cover!
      bodyContent = buildUmePageBlockXml(6, wrapInSdt) + COVER_HARD_PAGE_BREAK_XML + buildUmePageBlockXml(7, wrapInSdt);
    } else if (spec.ly === 7 || spec.ly === 10) {
      bodyContent = buildUmePageBlockXml(spec.ly, wrapInSdt);
    } else {
      bodyContent = buildUmePageBlockXml(spec.ly === 9 ? 9 : 6, wrapInSdt);
    }
    return wrapUmeCoverFlatOpc(bodyContent, spec, null);
  }

  function buildCoverBookWordOoxml(spec, wrapInSdt, forceUniversalA4) {
    if (spec && (spec.ly >= 6 && spec.ly <= 11)) {
      return buildUmeEditableCoverOoxml(spec, wrapInSdt);
    }
    const bgB64 = renderCoverBookJpegB64(spec);
    const logoB64 = renderCoverLogoPngB64(spec);
    const crestB64 = renderCoverCrestPngB64(spec);
    const pageW = 7560310; // A4 width in EMU (210mm)
    const pageH = 10692130; // A4 height in EMU (297mm)
    const isDarkFull = (spec.ly === 0 || spec.ly === 4);
    const isDarkHeader = isDarkFull || spec.ly === 5;
    const centerFrac = spec.ly === 3 ? (1.0 + 170 / 1240) * 0.5 : 0.5;
    const boxW = pageW * (spec.ly === 3 ? 0.72 : 0.80);
    const boxX = pageW * centerFrac - boxW * 0.5;
    const sealY = spec.motto ? 285 : 230;

    const bgAnchor = makeWordPicAnchor(1, "VTHOEURN_COVER_BG", "rIdImg1", 0, 0, pageW, pageH, true);
    const logoSz = pageW * (246 / 1240);
    const logoAnchor = makeWordPicAnchor(2, "VTHOEURN_COVER_LOGO", "rIdLogo", pageW * centerFrac - logoSz * 0.5, pageH * (sealY / 1754) - logoSz * 0.5, logoSz, logoSz, false);
    const crestSz = pageW * (250 / 1240);
    const crestAnchor = makeWordPicAnchor(3, "VTHOEURN_COVER_CREST", "rIdCrest", pageW * centerFrac - crestSz * 0.5, pageH * (1140 / 1754) - crestSz * 0.5, crestSz, crestSz, false);

    let boxes = bgAnchor + logoAnchor + crestAnchor;
    if (spec.motto) {
      const mCol = isDarkHeader ? spec.acc : spec.prim;
      boxes += makeWordTextBoxDrawing(1, boxX, pageH * 0.048, boxW, 560000,
        makeWPara(makeWRun("ព្រះរាជាណាចក្រកម្ពុជា", "Khmer OS Muol Light", 23, mCol, false), 20) +
        makeWPara(makeWRun("ជាតិ សាសនា ព្រះមហាក្សត្រ", "Khmer OS Muol Light", 23, mCol, false), 20));
    }

    const uniTop = pageH * ((sealY + 122) / 1754);
    boxes += makeWordTextBoxDrawing(2, boxX, uniTop, boxW, 480000,
      makeWPara(makeWRun("សាកលវិទ្យាល័យគ្រប់គ្រង និងសេដ្ឋកិច្ច", "Khmer OS Muol Light", 33, isDarkHeader ? spec.acc : spec.prim, false), 20));
    boxes += makeWordTextBoxDrawing(3, boxX, uniTop + 393700, boxW, 304800,
      makeWPara(makeWRun("UNIVERSITY OF MANAGEMENT AND ECONOMICS", "Segoe UI", 19, isDarkHeader ? "#FFFFFF" : spec.sub, true), 20));

    const titleTop = pageH * ((sealY + 355) / 1754);
    boxes += makeWordTextBoxDrawing(4, boxX, titleTop, boxW, 711200,
      makeWPara(makeWRun("សៀវភៅពន្យល់ស្លាយ", "Khmer OS Muol Light", 50, isDarkFull ? "#FFFFFF" : spec.txt, false), 20));
    boxes += makeWordTextBoxDrawing(5, boxX, titleTop + 711200, boxW, 1117600,
      makeWPara(makeWRun("មាត្រា ១៧-២១ នៃរដ្ឋធម្មនុញ្ញកម្ពុជា", "Khmer OS Muol Light", 31, isDarkFull ? spec.acc : spec.prim, false), 40) +
      makeWPara(makeWRun("ទល់នឹងទស្សនៈរបស់ប្លាតុង", "Khmer OS Muol Light", 31, isDarkFull ? spec.acc : spec.prim, false), 20));
    boxes += makeWordTextBoxDrawing(6, boxX, titleTop + 1828800, boxW, 431800,
      makeWPara(makeWRun("ស្តីពីបង្ហាញ • ការបកស្រាយច្បាប់ • ការប្រៀបធៀប", "Khmer OS Siemreap", 21, isDarkFull ? "#EAEAEA" : spec.sub, false), 20));

    const botTop = pageH * 0.72;
    const botBase = isDarkFull ? "#F5F5F5" : spec.txt;
    const botHi = isDarkFull ? spec.acc : spec.prim;
    boxes += makeWordTextBoxDrawing(7, boxX, botTop, boxW, 1879600,
      makeWPara(makeWRun("និស្សិត៖ ", "Khmer OS Siemreap", 24, botBase, false) + makeWRun("អេង ចាន់ធឿន", "Khmer OS Siemreap", 24, botHi, true), 100) +
      makeWPara(makeWRun("បរិញ្ញាបត្រជាន់ខ្ពស់ • ជំនាញរដ្ឋបាលសាធារណៈ", "Khmer OS Siemreap", 22, botBase, false), 100) +
      makeWPara(makeWRun("បង្រៀនដោយ៖ លោកគ្រូ ", "Khmer OS Siemreap", 24, botBase, false) + makeWRun("បណ្ឌិត ហុង ឡុង", "Khmer OS Siemreap", 24, botHi, true), 40));

    const innerPara = `<w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr>${boxes}</w:p>`;
    const bodyContent = wrapInSdt !== false
      ? `<w:sdt><w:sdtPr><w:alias w:val="V-thoeurn Coverbook"/><w:tag w:val="VTHOEURN_COVERBOOK"/></w:sdtPr><w:sdtContent>${innerPara}</w:sdtContent></w:sdt>`
      : innerPara;

    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">
  <pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">
    <pkg:xmlData>
      <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
        <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
      </Relationships>
    </pkg:xmlData>
  </pkg:part>
  <pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">
    <pkg:xmlData>
      <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
        <w:body>${forceUniversalA4 ? (bodyContent + COVER_A4_FINAL_SECTPR_XML) : bodyContent}</w:body>
      </w:document>
    </pkg:xmlData>
  </pkg:part>
  <pkg:part pkg:name="/word/_rels/document.xml.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">
    <pkg:xmlData>
      <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
        <Relationship Id="rIdImg1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/cover_bg.jpg"/>
        <Relationship Id="rIdLogo" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/cover_logo.png"/>
        <Relationship Id="rIdCrest" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/cover_crest.png"/>
      </Relationships>
    </pkg:xmlData>
  </pkg:part>
  <pkg:part pkg:name="/word/media/cover_bg.jpg" pkg:contentType="image/jpeg">
    <pkg:binaryData>${bgB64}</pkg:binaryData>
  </pkg:part>
  <pkg:part pkg:name="/word/media/cover_logo.png" pkg:contentType="image/png">
    <pkg:binaryData>${logoB64}</pkg:binaryData>
  </pkg:part>
  <pkg:part pkg:name="/word/media/cover_crest.png" pkg:contentType="image/png">
    <pkg:binaryData>${crestB64}</pkg:binaryData>
  </pkg:part>
</pkg:package>`;
  }

  async function insertPptxBase64Safe(b64) {
    const canKeepSource = typeof PowerPoint !== "undefined" &&
      PowerPoint.InsertSlideFormatting &&
      PowerPoint.InsertSlideFormatting.keepSourceFormatting;

    if (canKeepSource) {
      try {
        await PowerPoint.run(async (context) => {
          context.presentation.insertSlidesFromBase64(b64, {
            formatting: PowerPoint.InsertSlideFormatting.keepSourceFormatting
          });
          await context.sync();
        });
        return;
      } catch (e) {
        // Fall through to compatibility call without formatting option
      }
    }

    await PowerPoint.run(async (context) => {
      context.presentation.insertSlidesFromBase64(b64);
      await context.sync();
    });
  }

  async function insertSlideThemeMac(id) {
    if (typeof PowerPoint === "undefined" || typeof PowerPoint.run !== "function") {
      throw new Error("មុខងារគំរូ Slide ប្រើបានតែក្នុង Microsoft PowerPoint ប៉ុណ្ណោះ!");
    }
    const spec = SLIDE_BY_ID[id];
    if (!spec) throw new Error("រកមិនឃើញគំរូ Slide " + id);
    if (spec.tex > 0 && global.VthoeurnKbachTextures && global.VthoeurnKbachTextures.ensureTextureLoaded) {
      await global.VthoeurnKbachTextures.ensureTextureLoaded(spec.tex);
    }

    // Attempt 1: Insert full 46-slide template deck in one fast package
    try {
      const b64All = buildKhmerSlideTemplatePptxBase64(spec, 1, 46);
      await insertPptxBase64Safe(b64All);
      return "បានបន្ថែមគំរូ Slide ហូលខ្មែរ (46 ទំព័រ • កែអក្សរ & លុប Shapes បាន)!";
    } catch (firstErr) {
      // Attempt 2: Split into 2 compact batches (23 + 23 slides) for older Mac PowerPoint builds
      const b64Part1 = buildKhmerSlideTemplatePptxBase64(spec, 1, 23);
      await insertPptxBase64Safe(b64Part1);
      const b64Part2 = buildKhmerSlideTemplatePptxBase64(spec, 24, 46);
      await insertPptxBase64Safe(b64Part2);
      return "បានបន្ថែមគំរូ Slide ហូលខ្មែរ (46 ទំព័រ) ជោគជ័យ!";
    }
  }

  async function enforceA4PaperAllSections(context) {
    const A4_W_PT = 595.2756; // Exact 210 mm = 21.0 cm = 8.27 in
    const A4_H_PT = 841.8898; // Exact 297 mm = 29.7 cm = 11.69 in
    const a4Val = (Word.PaperSize && Word.PaperSize.a4) ? Word.PaperSize.a4 : "A4";
    const portVal = (Word.PageOrientation && Word.PageOrientation.portrait) ? Word.PageOrientation.portrait : "Portrait";

    const applyOne = async (ps) => {
      if (!ps) return;
      try { ps.orientation = portVal; await context.sync(); } catch (e) { /* ignore */ }
      let okPaper = false;
      try { ps.paperSize = a4Val; await context.sync(); okPaper = true; } catch (e) { /* fallback */ }
      let needDims = !okPaper;
      if (okPaper) {
        try {
          ps.load("pageWidth,pageHeight");
          await context.sync();
          if (Math.abs(Number(ps.pageWidth || 0) - A4_W_PT) > 2.5 || Math.abs(Number(ps.pageHeight || 0) - A4_H_PT) > 2.5) {
            needDims = true;
          }
        } catch (e) { /* ignore */ }
      }
      if (needDims) {
        try { ps.pageWidth = A4_W_PT; ps.pageHeight = A4_H_PT; await context.sync(); } catch (e) { /* ignore */ }
      }
    };

    try {
      if (context.document.pageSetup) await applyOne(context.document.pageSetup);
    } catch (e) { /* ignore */ }

    try {
      const secs = context.document.sections;
      secs.load("items");
      await context.sync();
      if (!secs.items || secs.items.length === 0) return;
      for (let i = 0; i < secs.items.length; i++) {
        await applyOne(secs.items[i].pageSetup);
      }
    } catch (e) { /* ignore */ }
  }

  function extractExistingCoverStateFromSec0(sec0Ooxml) {
    const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    const R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const PKG_NS = "http://schemas.microsoft.com/office/2006/xmlPackage";
    const REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships";
    const empty = { p1Xml: null, p2Xml: null, otherP1Xml: null, extraMedia: null, hasAnyCover: false, hasNonCoverContent: false };
    if (!sec0Ooxml) return empty;

    try {
      const cleanOx = String(sec0Ooxml).replace(/^\uFEFF/, "");
      const doc = new DOMParser().parseFromString(cleanOx, "application/xml");
      const bodies = doc.getElementsByTagNameNS(W_NS, "body");
      if (!bodies || bodies.length === 0) return empty;
      const body = bodies[0];
      const ser = new XMLSerializer();

      const cleanCoverClone = (node, normalizeUmeRels) => {
        const clone = node.cloneNode(true);
        // Strip any embedded sectPr or page-break runs so our clean 2-page separator controls pagination
        const sectPrs = Array.from(clone.getElementsByTagNameNS(W_NS, "sectPr"));
        for (const sp of sectPrs) { if (sp.parentNode) sp.parentNode.removeChild(sp); }
        const pBrs = Array.from(clone.getElementsByTagNameNS(W_NS, "pageBreakBefore"));
        for (const pb of pBrs) { if (pb.parentNode) pb.parentNode.removeChild(pb); }
        const brs = Array.from(clone.getElementsByTagNameNS(W_NS, "br"));
        for (const br of brs) {
          const bt = br.getAttributeNS(W_NS, "type") || br.getAttribute("w:type") || "";
          if (bt === "page" && br.parentNode) br.parentNode.removeChild(br);
        }
        if (normalizeUmeRels) {
          const pics = Array.from(clone.getElementsByTagName("*")).filter(n => n.localName === "pic");
          for (const pic of pics) {
            const cNvPr = Array.from(pic.getElementsByTagName("*")).find(n => n.localName === "cNvPr");
            const blip = Array.from(pic.getElementsByTagName("*")).find(n => n.localName === "blip");
            if (cNvPr && blip) {
              const nm = cNvPr.getAttribute("name") || "";
              if (nm.indexOf("LOGO_UME") !== -1) {
                blip.setAttributeNS(R_NS, "r:embed", "rIdUme");
              } else if (nm.indexOf("LOGO_MOEYS") !== -1) {
                blip.setAttributeNS(R_NS, "r:embed", "rIdMoeys");
              }
            }
          }
        }
        return ser.serializeToString(clone);
      };

      const hasTextOutsideDrawing = (el) => {
        const ts = Array.from(el.getElementsByTagNameNS(W_NS, "t"));
        for (const t of ts) {
          let cur = t.parentNode;
          let inDraw = false;
          while (cur && cur !== el) {
            if (cur.localName === "drawing" || cur.localName === "txbxContent" || cur.localName === "pict") {
              inDraw = true;
              break;
            }
            cur = cur.parentNode;
          }
          if (!inDraw && (t.textContent || "").trim().length > 0) return true;
        }
        return false;
      };

      let p1Node = null;
      let p2Node = null;
      let otherP1Node = null;
      let hadMergedP1P2 = false;
      let hasNonCoverContent = false;

      for (let i = 0; i < body.childNodes.length; i++) {
        const ch = body.childNodes[i];
        if (ch.nodeType !== 1) continue;
        if (ch.localName === "sectPr" || ch.localName === "bookmarkStart" || ch.localName === "bookmarkEnd") continue;
        const xmlStr = ser.serializeToString(ch);
        const hasP1 = xmlStr.indexOf("VTHOEURN_COVER_P1_") !== -1;
        const hasP2 = xmlStr.indexOf("VTHOEURN_COVER_P2_") !== -1;
        const hasOther = xmlStr.indexOf("VTHOEURN_COVER_BG") !== -1 || xmlStr.indexOf("VTHOEURN_COVER_LOGO") !== -1;

        if (hasP1 && hasP2) {
          // Previously merged/overlapped P1+P2 paragraph -> mark so we auto-separate onto Page 1 & Page 2!
          hadMergedP1P2 = true;
        } else if (hasP1) {
          p1Node = ch;
        } else if (hasP2) {
          p2Node = ch;
        } else if (hasOther) {
          otherP1Node = ch;
        } else if (ch.localName === "tbl") {
          hasNonCoverContent = true;
        } else if (hasTextOutsideDrawing(ch)) {
          hasNonCoverContent = true;
        } else if (ch.getElementsByTagNameNS(W_NS, "drawing").length > 0) {
          hasNonCoverContent = true;
        }
      }

      let extraMedia = null;
      if (otherP1Node) {
        // Preserve media & non-conflicting rels for cb_01..cb_70 when paired with Page 2 cb_72
        let relsXml = "";
        let partsXml = "";
        const parts = Array.from(doc.getElementsByTagNameNS(PKG_NS, "part"));
        for (const pt of parts) {
          const nm = pt.getAttribute("pkg:name") || pt.getAttribute("name") || "";
          if (nm.indexOf("/word/media/") === 0 && nm !== "/word/media/ume_logo.png" && nm !== "/word/media/moeys_logo.png") {
            partsXml += ser.serializeToString(pt);
          } else if (nm === "/word/_rels/document.xml.rels") {
            const rels = Array.from(pt.getElementsByTagNameNS(REL_NS, "Relationship"));
            for (const rl of rels) {
              const id = rl.getAttribute("Id") || "";
              const tg = rl.getAttribute("Target") || "";
              if (tg.indexOf("media/") === 0 && id !== "rIdUme" && id !== "rIdMoeys") {
                relsXml += `<Relationship Id="${escXml(id)}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="${escXml(tg)}"/>`;
              }
            }
          }
        }
        extraMedia = { relsXml, partsXml };
      }

      return {
        p1Xml: p1Node ? cleanCoverClone(p1Node, true) : (hadMergedP1P2 ? buildUmePageBlockXml(6, true) : null),
        p2Xml: p2Node ? cleanCoverClone(p2Node, true) : (hadMergedP1P2 ? buildUmePageBlockXml(7, true) : null),
        otherP1Xml: otherP1Node ? cleanCoverClone(otherP1Node, false) : null,
        extraMedia,
        hasAnyCover: !!(p1Node || p2Node || otherP1Node || hadMergedP1P2),
        hasNonCoverContent
      };
    } catch (e) {
      return empty;
    }
  }

  function buildTargetCoverFlatOpc(spec, state, wrapInSdt, forceUniversalA4) {
    if (spec.ly === 8 || spec.ly === 11) {
      const p1Ly = spec.ly === 11 ? 9 : 6;
      const p2Ly = spec.ly === 11 ? 10 : 7;
      const bodyXml = buildUmePageBlockXml(p1Ly, wrapInSdt) + COVER_HARD_PAGE_BREAK_XML + buildUmePageBlockXml(p2Ly, wrapInSdt);
      return wrapUmeCoverFlatOpc(bodyXml, spec, null, forceUniversalA4);
    }
    if (spec.ly === 7 || spec.ly === 10) {
      const freshP2 = buildUmePageBlockXml(spec.ly, wrapInSdt);
      if (state && state.p1Xml) {
        return wrapUmeCoverFlatOpc(state.p1Xml + COVER_HARD_PAGE_BREAK_XML + freshP2, spec, null, forceUniversalA4);
      }
      if (state && state.otherP1Xml) {
        return wrapUmeCoverFlatOpc(state.otherP1Xml + COVER_HARD_PAGE_BREAK_XML + freshP2, spec, state.extraMedia, forceUniversalA4);
      }
      return wrapUmeCoverFlatOpc(freshP2, spec, null, forceUniversalA4);
    }
    if (spec.ly === 6 || spec.ly === 9) {
      const freshP1 = buildUmePageBlockXml(spec.ly, wrapInSdt);
      if (state && state.p2Xml) {
        return wrapUmeCoverFlatOpc(freshP1 + COVER_HARD_PAGE_BREAK_XML + state.p2Xml, spec, null, forceUniversalA4);
      }
      return wrapUmeCoverFlatOpc(freshP1, spec, null, forceUniversalA4);
    }
    // Standard 1-page coverbook (cb_01..cb_70)
    return buildCoverBookWordOoxml(spec, wrapInSdt, forceUniversalA4);
  }

  function buildSplitCoverFlatOpcs(spec, state) {
    // Returns strictly single-page OOXML payloads (ZERO internal <w:sectPr>!) so Mac Word NEVER collapses or overlaps Page 1 & Page 2!
    if (spec.ly === 8 || spec.ly === 11) {
      const p1Ly = spec.ly === 11 ? 9 : 6;
      const p2Ly = spec.ly === 11 ? 10 : 7;
      return {
        isTwoPage: true,
        p1Ooxml: wrapUmeCoverFlatOpc(buildUmePageBlockXml(p1Ly, false), spec, null, false),
        p2Ooxml: wrapUmeCoverFlatOpc(buildUmePageBlockXml(p2Ly, false), spec, null, false)
      };
    }
    if (spec.ly === 7 || spec.ly === 10) {
      const freshP2 = wrapUmeCoverFlatOpc(buildUmePageBlockXml(spec.ly, false), spec, null, false);
      if (state && state.p1Xml) {
        return {
          isTwoPage: true,
          p1Ooxml: wrapUmeCoverFlatOpc(state.p1Xml, spec, null, false),
          p2Ooxml: freshP2
        };
      }
      if (state && state.otherP1Xml) {
        return {
          isTwoPage: true,
          p1Ooxml: wrapUmeCoverFlatOpc(state.otherP1Xml, spec, state.extraMedia, false),
          p2Ooxml: freshP2
        };
      }
      return { isTwoPage: false, p1Ooxml: freshP2, p2Ooxml: null };
    }
    if (spec.ly === 6 || spec.ly === 9) {
      const freshP1 = wrapUmeCoverFlatOpc(buildUmePageBlockXml(spec.ly, false), spec, null, false);
      if (state && state.p2Xml) {
        return {
          isTwoPage: true,
          p1Ooxml: freshP1,
          p2Ooxml: wrapUmeCoverFlatOpc(state.p2Xml, spec, null, false)
        };
      }
      return { isTwoPage: false, p1Ooxml: freshP1, p2Ooxml: null };
    }
    return {
      isTwoPage: false,
      p1Ooxml: buildCoverBookWordOoxml(spec, false, false),
      p2Ooxml: null
    };
  }

  async function applyCoverPackageInWord(context, spec, _wrapInSdt) {
    // 1. Always switch paper size to exact ISO A4 (210x297mm / 8.27x11.69in) first!
    await enforceA4PaperAllSections(context);

    const sections = context.document.sections;
    sections.load("items");
    await context.sync();

    const bodyRangeAll = context.document.body.getRange(Word.RangeLocation.whole);
    const fullOx = bodyRangeAll.getOoxml();
    await context.sync();

    const fullState = extractExistingCoverStateFromSec0(fullOx.value);
    const sec0Ox = sections.items[0].body.getOoxml();
    await context.sync();
    const sec0State = extractExistingCoverStateFromSec0(sec0Ox.value);

    const state = {
      p1Xml: fullState.p1Xml || sec0State.p1Xml,
      p2Xml: fullState.p2Xml || sec0State.p2Xml,
      otherP1Xml: fullState.otherP1Xml || sec0State.otherP1Xml,
      extraMedia: fullState.extraMedia || sec0State.extraMedia,
      hasAnyCover: fullState.hasAnyCover || sec0State.hasAnyCover,
      hasNonCoverContent: fullState.hasNonCoverContent
    };

    const split = buildSplitCoverFlatOpcs(spec, state);
    const onlyCoversInDoc = !fullState.hasNonCoverContent;

    if (onlyCoversInDoc) {
      // Document is blank or contains ONLY cover page(s):
      // Clear body cleanly -> Insert Page 1 into Section 1 -> Native Word sectionNext break -> Insert Page 2 into Section 2!
      // ZERO internal <w:sectPr> inside insertOoxml => 100% IMPOSSIBLE for Mac Word to overlap Page 1 & Page 2 or create a blank Page 1!
      context.document.body.clear();
      await context.sync();

      if (split.isTwoPage) {
        context.document.body.insertOoxml(split.p1Ooxml, Word.InsertLocation.replace);
        await context.sync();

        context.document.body.insertBreak(Word.BreakType.sectionNext, Word.InsertLocation.end);
        await context.sync();

        sections.load("items");
        await context.sync();

        if (sections.items.length >= 2) {
          try {
            const h2 = sections.items[1].getHeader(Word.HeaderFooterType.primary);
            const f2 = sections.items[1].getFooter(Word.HeaderFooterType.primary);
            if (h2 && "linkToPrevious" in h2) h2.linkToPrevious = false;
            if (f2 && "linkToPrevious" in f2) f2.linkToPrevious = false;
            sections.items[0].getHeader(Word.HeaderFooterType.primary).clear();
            sections.items[0].getFooter(Word.HeaderFooterType.primary).clear();
            h2.clear();
            f2.clear();
            await context.sync();
          } catch (e) { /* ignore header/footer unlink fallback */ }

          sections.items[1].body.insertOoxml(split.p2Ooxml, Word.InsertLocation.replace);
          await context.sync();
        }
      } else {
        context.document.body.insertOoxml(split.p1Ooxml, Word.InsertLocation.replace);
        await context.sync();
      }
    } else {
      // Document ALREADY has thesis content -> snapshot existing Header/Footer BEFORE touching cover sections!
      const origSecCount = sections.items.length;
      let savedHdrOx = "";
      let savedFtrOx = "";
      let hasExistingThesisHf = false;
      try {
        const lastSec = sections.items[Math.max(0, origSecCount - 1)];
        const hdrRes = lastSec.getHeader(Word.HeaderFooterType.primary).getOoxml();
        const ftrRes = lastSec.getFooter(Word.HeaderFooterType.primary).getOoxml();
        await context.sync();
        savedHdrOx = (hdrRes && hdrRes.value) ? hdrRes.value : "";
        savedFtrOx = (ftrRes && ftrRes.value) ? ftrRes.value : "";
        const oxTools = global.VthoeurnOoxml;
        if (oxTools && typeof oxTools.hasThesisHeaderFooterInOoxml === "function") {
          hasExistingThesisHf = oxTools.hasThesisHeaderFooterInOoxml(savedHdrOx) || oxTools.hasThesisHeaderFooterInOoxml(savedFtrOx);
        } else {
          hasExistingThesisHf = (savedHdrOx.indexOf("SECTION") !== -1 || savedFtrOx.indexOf("SECTION") !== -1 || savedHdrOx.indexOf("<w:tbl") !== -1 || savedFtrOx.indexOf("<w:tbl") !== -1);
        }
      } catch (hfReadErr) { /* ignore */ }

      // Helper: extract clean paragraph-joined text from section OOXML WITHOUT splitting Khmer words across <w:t> runs!
      const extractSectionPlainText = (ox) => {
        if (!ox || typeof ox !== "string") return "";
        try {
          const d = new DOMParser().parseFromString(ox.replace(/^\uFEFF/, ""), "application/xml");
          const W_NS_L = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
          const ps = Array.from(d.getElementsByTagNameNS(W_NS_L, "p"));
          if (ps.length > 0) {
            return ps.map((p) => Array.from(p.getElementsByTagNameNS(W_NS_L, "t")).map((t) => t.textContent || "").join("")).join("\n");
          }
        } catch (e) { /* regex fallback */ }
        const pMatches = ox.match(/<w:p\b[\s\S]*?<\/w:p>/g) || [];
        if (pMatches.length > 0) {
          return pMatches.map((pm) => {
            const ts = pm.match(/<w:t\b[^>]*>([\s\S]*?)<\/w:t>/g) || [];
            return ts.map((x) => x.replace(/<[^>]+>/g, "")).join("");
          }).join("\n");
        }
        return ox.replace(/<[^>]+>/g, "");
      };

      // Detect leading cover section(s) cleanly (including placeholder text cover created by Format Thesis!)
      let coverSecCount = 0;
      const isPlaceholderCoverSec = (ox) => {
        if (!ox) return false;
        const plain = extractSectionPlainText(ox).replace(/\s+/g, " ").trim();
        if (plain.length === 0) return true;
        const hasFmOrCh = /គណៈកម្មការពិនិត្យវាយតំលៃ|សេចក្តីថ្លែងអំណរគុណ|មូលន័យសង្ខេប|មាតិកា|ជំពូកទី/.test(plain);
        return !hasFmOrCh && plain.length < 360 && /សាកលវិទ្យាល័យ|សារណា|ប្រធានបទ|គ្រប់គ្រង|និស្សិត/.test(plain);
      };
      if (sections.items.length >= 2 && (!sec0State.hasNonCoverContent || isPlaceholderCoverSec(sec0Ox.value))) {
        coverSecCount = 1;
        if (sections.items.length >= 3) {
          const sec1Ox = sections.items[1].body.getOoxml();
          await context.sync();
          const sec1State = extractExistingCoverStateFromSec0(sec1Ox.value);
          if (!sec1State.hasNonCoverContent && sec1State.hasAnyCover) {
            coverSecCount = 2;
          }
        }
      }

      const needSecs = split.isTwoPage ? 2 : 1;
      let addedSecs = 0;
      while (coverSecCount < needSecs) {
        const topRange = context.document.body.getRange(Word.RangeLocation.start);
        topRange.insertBreak(Word.BreakType.sectionNext, Word.InsertLocation.before);
        await context.sync();
        coverSecCount++;
        addedSecs++;
      }

      sections.load("items");
      await context.sync();

      if (split.isTwoPage && sections.items.length >= 2) {
        sections.items[0].body.insertOoxml(split.p1Ooxml, Word.InsertLocation.replace);
        await context.sync();
        sections.items[1].body.insertOoxml(split.p2Ooxml, Word.InsertLocation.replace);
        await context.sync();
      } else {
        sections.items[0].body.insertOoxml(split.p1Ooxml, Word.InsertLocation.replace);
        await context.sync();
      }

      // CRITICAL MAC FIX (v31): ALWAYS detect exact post-insert Front Matter (i..viii) & Main Body section numbers using DOM <w:t> concatenation (ZERO split-word misses!),
      // and ALWAYS rebuild FRESH SECTION-aware Header Top & Footer Bottom so Front Matter Roman (i..viii) AND Main Header/Footer NEVER vanish!
      let savedOpts = global.__vthoeurnLastThesisHf || null;
      if (!savedOpts) {
        try { savedOpts = JSON.parse(localStorage.getItem("vthoeurn_last_thesis_hf") || "null"); } catch (e) { /* ignore */ }
      }
      if (hasExistingThesisHf || savedOpts) {
        try {
          let newFrontSec = 0;
          let newMainMinSec = 0;
          const totalSecs = sections.items.length;
          for (let s = coverSecCount; s < totalSecs; s++) {
            const sbRes = sections.items[s].body.getOoxml();
            await context.sync();
            const txt = extractSectionPlainText((sbRes && sbRes.value) || "");
            if (!newFrontSec && /គណៈកម្មការពិនិត្យ|វាយតំលៃ|សេចក្តីអំណះអំណាង|សេចក្តីថ្លែងអំណរគុណ|មូលន័យសង្ខេប|បញ្ជីអក្សរកាត់|អារម្ភកថា|មាតិកា/.test(txt)) {
              newFrontSec = s + 1; // 1-based Word SECTION number
            } else if (!newMainMinSec && (/ជំពូកទី|CHAPTER\s+1|សេចក្តីផ្តើម/.test(txt) || (newFrontSec > 0 && (s + 1) > newFrontSec))) {
              newMainMinSec = s + 1;
            }
          }
          if (!newFrontSec && totalSecs >= coverSecCount + 2) {
            // Standard 3-part Thesis (Cover(s) + Front Matter + Main Body): section right after covers is Front Matter!
            newFrontSec = coverSecCount + 1;
          }
          if (!newMainMinSec) {
            newMainMinSec = newFrontSec > 0 ? Math.min(totalSecs, newFrontSec + 1) : Math.min(totalSecs, coverSecCount + 1);
          }

          const oxTools = global.VthoeurnOoxml;
          const extracted = (oxTools && typeof oxTools.extractThesisHfTextsFromOoxml === "function")
            ? oxTools.extractThesisHfTextsFromOoxml(savedHdrOx, savedFtrOx)
            : { topLeft: "", topRight: "", bottomLeft: "", bottomRight: "", pageNumMode: "khmer" };

          const topLeft = (savedOpts && savedOpts.topLeft) || extracted.topLeft || "សាកលវិទ្យាល័យគ្រប់គ្រង និងសេដ្ឋកិច្ច";
          const topRight = (savedOpts && savedOpts.topRight) || extracted.topRight || "(ប្រធានបទ)";
          const bottomLeft = (savedOpts && savedOpts.bottomLeft) || extracted.bottomLeft || "ចងក្រង និងរៀបរៀងដោយនិស្សិតជំនាន់ទី.....";
          const bottomRight = (savedOpts && savedOpts.bottomRight) || extracted.bottomRight || "ឯកទេស..........";
          const pageNumMode = (savedOpts && savedOpts.pageNumMode) || extracted.pageNumMode || "khmer";
          const topLineSizePt = (savedOpts && savedOpts.topLineSizePt !== undefined) ? Number(savedOpts.topLineSizePt) : 1.0;
          const bottomLineSizePt = (savedOpts && savedOpts.bottomLineSizePt !== undefined) ? Number(savedOpts.bottomLineSizePt) : 1.0;

          let targetHdrOx = savedHdrOx;
          let targetFtrOx = savedFtrOx;

          // PRIORITY #1: Fresh clean SECTION-aware Header & Footer rebuild (avoids dirty round-tripped Mac Word rels & stale field caches!)
          if (oxTools && typeof oxTools.buildThesisSectionAwareHeaderOoxml === "function") {
            targetHdrOx = oxTools.buildThesisSectionAwareHeaderOoxml(topLeft, topRight, newMainMinSec, topLineSizePt);
          } else if (oxTools && typeof oxTools.retargetThesisHeaderFooterOoxml === "function") {
            targetHdrOx = oxTools.retargetThesisHeaderFooterOoxml(savedHdrOx, newFrontSec, newMainMinSec, addedSecs);
          }

          if (oxTools && typeof oxTools.buildThesisSectionAwareFooterOoxml === "function") {
            targetFtrOx = oxTools.buildThesisSectionAwareFooterOoxml(bottomLeft, bottomRight, pageNumMode, newFrontSec, newMainMinSec, bottomLineSizePt);
          } else if (oxTools && typeof oxTools.retargetThesisHeaderFooterOoxml === "function") {
            targetFtrOx = oxTools.retargetThesisHeaderFooterOoxml(savedFtrOx, newFrontSec, newMainMinSec, addedSecs);
          }

          // Persist updated section indices so subsequent Coverbook switches stay 100% synced!
          try {
            const updatedHf = { topLeft, topRight, bottomLeft, bottomRight, pageNumMode, topLineSizePt, bottomLineSizePt, frontSec: newFrontSec, mainMinSec: newMainMinSec };
            global.__vthoeurnLastThesisHf = updatedHf;
            localStorage.setItem("vthoeurn_last_thesis_hf", JSON.stringify(updatedHf));
          } catch (e) { /* ignore */ }

          for (let s = 0; s < totalSecs; s++) {
            const hdrObj = sections.items[s].getHeader(Word.HeaderFooterType.primary);
            const ftrObj = sections.items[s].getFooter(Word.HeaderFooterType.primary);
            if (targetHdrOx) hdrObj.insertOoxml(targetHdrOx, Word.InsertLocation.replace);
            if (targetFtrOx) ftrObj.insertOoxml(targetFtrOx, Word.InsertLocation.replace);
          }
          await context.sync();

          // Force-refresh fields inside Headers & Footers so Mac Word IMMEDIATELY renders Roman i..viii & Main Header/Footer!
          try {
            for (let s = 0; s < totalSecs; s++) {
              const hFlds = sections.items[s].getHeader(Word.HeaderFooterType.primary).fields;
              const fFlds = sections.items[s].getFooter(Word.HeaderFooterType.primary).fields;
              if (hFlds && typeof hFlds.load === "function") hFlds.load("items");
              if (fFlds && typeof fFlds.load === "function") fFlds.load("items");
            }
            await context.sync();
            for (let s = 0; s < totalSecs; s++) {
              const hItems = (sections.items[s].getHeader(Word.HeaderFooterType.primary).fields || {}).items || [];
              const fItems = (sections.items[s].getFooter(Word.HeaderFooterType.primary).fields || {}).items || [];
              for (const fl of hItems) { if (typeof fl.updateResult === "function") fl.updateResult(); }
              for (const fl of fItems) { if (typeof fl.updateResult === "function") fl.updateResult(); }
            }
            await context.sync();
          } catch (updErr) { /* older WordApi auto-updates via w:updateFields */ }
        } catch (restoreErr) { /* best effort preserve */ }
      }
    }

    // Re-confirm exact ISO A4 (210x297mm / 8.27x11.69in) across ALL sections after insertion!
    await enforceA4PaperAllSections(context);
  }

  async function insertCoverBookMac(id) {
    if (typeof Word === "undefined" || typeof Word.run !== "function") {
      throw new Error("មុខងារគម្រប Coverbook ប្រើបានតែក្នុង Microsoft Word ប៉ុណ្ណោះ!");
    }
    const spec = COVER_BY_ID[id];
    if (!spec) throw new Error("រកមិនឃើញគម្រប " + id);
    if (spec.tex > 0 && global.VthoeurnKbachTextures && global.VthoeurnKbachTextures.ensureTextureLoaded) {
      await global.VthoeurnKbachTextures.ensureTextureLoaded(spec.tex);
    }

    try {
      await Word.run(async (context) => {
        await applyCoverPackageInWord(context, spec, true);
      });
    } catch (sdtErr) {
      // Fallback without <w:sdt> wrapper for older Mac Word builds
      await Word.run(async (context) => {
        await applyCoverPackageInWord(context, spec, false);
      });
    }

    if (spec.ly === 11) {
      return "បានបង្កើតគម្របសារណា UME បរិញ្ញាបត្រ ទាំង ២ ទំព័រ (ទំព័រទី ១ ត្នោត + ទំព័រទី ២ ស • ក្រដាស A4 ស្មើគ្នា) រួចរាល់!";
    }
    if (spec.ly === 8) {
      return "បានបង្កើតគម្របសារណា UME អនុបណ្ឌិត ទាំង ២ ទំព័រ (ទំព័រទី ១ + ទំព័រទី ២ • ក្រដាស A4 ស្មើគ្នា) រួចរាល់!";
    }
    if (spec.ly === 7 || spec.ly === 10) {
      return "បានដាក់គម្របក្នុង UME (ទំព័រទី ២ • A4) ដោយស្វ័យប្រវត្តិរួចរាល់!";
    }
    return "បានបង្កើតគម្រប Coverbook សាលាស្អាតរួចរាល់ (ក្រដាស A4 • អាចចុចកែអក្សរ & ប្តូរ Logo បាន)!";
  }

  global.VthoeurnKhmerTemplates = {
    SLIDE_THEMES,
    COVER_BOOKS,
    renderSlideBgJpegBytes,
    insertPptxBase64Safe,
    buildKhmerSlideTemplatePptxBase64,
    buildCoverBookWordOoxml,
    insertSlideThemeMac,
    insertCoverBookMac,
    _coverTest: { extractExistingCoverStateFromSec0, buildTargetCoverFlatOpc, buildSplitCoverFlatOpcs, COVER_BY_ID }
  };
})(window);

// === VTHOEURN_PDF2DOCX_MAC_FALLBACK_V33 ===
if (typeof window !== 'undefined' && !window.VthoeurnPdfToDocxMac) {
/* global Office, Word, DecompressionStream, CompressionStream */
(function (global) {
  "use strict";

  // ==================== 1. KHMER PDF UNICODE REPAIR (100% PARITY WITH WINDOWS C#) ====================
  const KH_CLUSTER = "[\u1780-\u17A2](?:\u17D2[\u1780-\u17A2])*[\u17C9\u17CA]?";
  const RX_SPACE_BEFORE_MARK = /([\u1780-\u17D3])[ \t\u00A0]+([\u17B6-\u17D3\u17DD])/g;
  const RX_SPACE_AFTER_COENG = /\u17D2[ \t\u00A0]+([\u1780-\u17A2])/g;
  const RX_SPLIT_AO = new RegExp("(^|[^\u1780-\u17A2\u17D2])\u17C1(" + KH_CLUSTER + ")\u17B6", "g");
  const RX_SPLIT_AU = new RegExp("(^|[^\u1780-\u17A2\u17D2])\u17C1(" + KH_CLUSTER + ")\u17C5", "g");
  const RX_SPLIT_OE = new RegExp("(^|[^\u1780-\u17A2\u17D2])\u17C1(" + KH_CLUSTER + ")\u17B8", "g");
  const RX_SPLIT_YA = new RegExp("(^|[^\u1780-\u17A2\u17D2])\u17C1(" + KH_CLUSTER + ")\u17C0", "g");
  const RX_SPLIT_UE = new RegExp("(^|[^\u1780-\u17A2\u17D2])\u17C1(" + KH_CLUSTER + ")\u17BF", "g");
  const RX_LEAD_COENG_RO = /(^|[^\u1780-\u17A2])\u17D2\u179A([\u1780-\u17A2])/g;
  const RX_LEAD_PRE_VOWEL = new RegExp("(^|[^\u1780-\u17A2\u17D2])([\u17C1\u17C2\u17C3])(" + KH_CLUSTER + ")", "g");
  const RX_VOWEL_BEFORE_COENG = /([\u17B6-\u17C5])(\u17D2[\u1780-\u17A2])/g;
  const RX_VOWEL_BEFORE_REG = /([\u17B6-\u17C5])([\u17C9\u17CA])/g;
  const RX_SIGN_BEFORE_VOWEL = /([\u17C6-\u17C8\u17CB-\u17D1\u17DD])([\u17B6-\u17C5])/g;
  const RX_DUP_MARK = /([\u17B6-\u17D1\u17DD])\1+/g;

  function containsKhmer(s) { return /[\u1780-\u17FF]/.test(String(s || "")); }

  function repairKhmerPdfText(input) {
    let s = String(input || "");
    if (!containsKhmer(s)) return { text: s, repairs: 0 };
    let repairs = 0;
    const apply = (fn) => { const n = fn(s); if (n !== s) { s = n; repairs++; } };
    apply((t) => t.replace(/[\uFEFF\u00AD\u200C\u200D]/g, ""));
    apply((t) => t.replace(RX_SPACE_BEFORE_MARK, "$1$2").replace(RX_SPACE_AFTER_COENG, "\u17D2$1"));
    apply((t) => t.replace(RX_LEAD_COENG_RO, "$1$2\u17D2\u179A"));
    apply((t) => t.replace(RX_SPLIT_AO, "$1$2\u17C4").replace(RX_SPLIT_AU, "$1$2\u17C5").replace(RX_SPLIT_OE, "$1$2\u17BE").replace(RX_SPLIT_YA, "$1$2\u17C0").replace(RX_SPLIT_UE, "$1$2\u17BF"));
    apply((t) => t.replace(RX_LEAD_PRE_VOWEL, "$1$3$2"));
    apply((t) => t.replace(/\u17C1\u17B6/g, "\u17C4").replace(/\u17C1\u17B8/g, "\u17BE").replace(/\u17C1\u17C0/g, "\u17C0").replace(/\u17C1\u17BF/g, "\u17BF").replace(/\u17C1\u17C5/g, "\u17C5"));
    for (let p = 0; p < 2; p++) {
      const prev = s;
      s = s.replace(RX_VOWEL_BEFORE_COENG, "$2$1").replace(RX_VOWEL_BEFORE_REG, "$2$1").replace(RX_SIGN_BEFORE_VOWEL, "$2$1").replace(RX_DUP_MARK, "$1");
      if (s !== prev) repairs++; else break;
    }
    return { text: s, repairs };
  }

  // ==================== 2. ZLIB / PNG-PREDICTOR DECOMPRESSOR (SAFARI/WEBKIT & NODE) ====================
  async function zlibDecompress(u8) {
    if (!u8 || u8.length < 2) return u8 || new Uint8Array(0);
    if (typeof process !== "undefined" && process.versions && process.versions.node) {
      const zlib = require("zlib");
      try { return new Uint8Array(zlib.inflateSync(u8)); } catch (e) {
        try { return new Uint8Array(zlib.inflateRawSync(u8)); } catch (e2) { return u8; }
      }
    }
    if (typeof DecompressionStream !== "undefined") {
      for (const fmt of ["deflate", "deflate-raw"]) {
        try {
          const ds = new DecompressionStream(fmt);
          const w = ds.writable.getWriter();
          w.write(u8); w.close();
          const buf = await new Response(ds.readable).arrayBuffer();
          return new Uint8Array(buf);
        } catch (e) { /* try next */ }
      }
    }
    return u8;
  }

  function undoPngPredictor(data, columns, colors, bpc) {
    if (!data || columns <= 0) return data;
    const bpp = Math.max(1, Math.floor((colors * bpc + 7) / 8));
    const stride = Math.floor((columns * colors * bpc + 7) / 8);
    const rowSize = stride + 1;
    if (rowSize <= 1 || data.length < rowSize) return data;
    const rows = Math.floor(data.length / rowSize);
    const out = new Uint8Array(rows * stride);
    const prev = new Uint8Array(stride);
    for (let r = 0; r < rows; r++) {
      const inOff = r * rowSize, outOff = r * stride, filt = data[inOff];
      for (let c = 0; c < stride; c++) {
        const raw = data[inOff + 1 + c];
        const left = c >= bpp ? out[outOff + c - bpp] : 0;
        const up = prev[c];
        const ul = c >= bpp ? prev[c - bpp] : 0;
        let v = raw;
        if (filt === 1) v = raw + left;
        else if (filt === 2) v = raw + up;
        else if (filt === 3) v = raw + ((left + up) >> 1);
        else if (filt === 4) {
          const p = left + up - ul, pa = Math.abs(p - left), pb = Math.abs(p - up), pc = Math.abs(p - ul);
          v = raw + ((pa <= pb && pa <= pc) ? left : (pb <= pc ? up : ul));
        }
        out[outOff + c] = v & 0xFF;
      }
      prev.set(out.subarray(outOff, outOff + stride), 0);
    }
    return out;
  }

  function bytesToLatin1(u8, start, end) {
    const s = start || 0, e = end == null ? u8.length : end;
    let out = "";
    for (let i = s; i < e; i += 0x8000) out += String.fromCharCode.apply(null, u8.subarray(i, Math.min(e, i + 0x8000)));
    return out;
  }

  function getInt(dict, key, defVal) {
    const m = new RegExp("/" + key + "\\s+(-?\\d+)").exec(dict || "");
    return m ? parseInt(m[1], 10) : defVal;
  }
  function getRef(dict, key) {
    const m = new RegExp("/" + key + "\\s+(\\d+)\\s+\\d+\\s+R\\b").exec(dict || "");
    return m ? parseInt(m[1], 10) : -1;
  }
  function extractArray(dict, key) {
    const m = new RegExp("/" + key + "\\s*\\[").exec(dict || "");
    if (!m) return "";
    let depth = 0, st = m.index + m[0].length - 1;
    for (let i = st; i < dict.length; i++) {
      if (dict[i] === "[") depth++;
      else if (dict[i] === "]") { depth--; if (depth === 0) return dict.slice(st, i + 1); }
    }
    return "";
  }
  function extractSubDict(dict, key) {
    const m = new RegExp("/" + key + "\\s*<<").exec(dict || "");
    if (!m) return "";
    let depth = 0, st = m.index + m[0].length - 2;
    for (let i = st; i + 1 < dict.length; i++) {
      if (dict[i] === "<" && dict[i + 1] === "<") { depth++; i++; }
      else if (dict[i] === ">" && dict[i + 1] === ">") { depth--; i++; if (depth === 0) return dict.slice(st, i + 1); }
    }
    return "";
  }

  // ==================== 3. PDF OBJECT READER + /ToUnicode + /W + IMAGES ====================
  async function parsePdfBytes(pdfBytes) {
    const u8 = pdfBytes instanceof Uint8Array ? pdfBytes : new Uint8Array(pdfBytes);
    const latin1 = bytesToLatin1(u8);
    const objOffsets = new Map();
    const cache = new Map();

    const rxObj = /(?:^|[\r\n\s])(\d+)\s+\d+\s+obj(?=[\s<[/\(])/g;
    let mo;
    while ((mo = rxObj.exec(latin1)) !== null) {
      objOffsets.set(parseInt(mo[1], 10), mo.index + mo[0].length);
    }

    async function getObject(id) {
      if (cache.has(id)) return cache.get(id);
      if (!objOffsets.has(id)) return null;
      const off = objOffsets.get(id);
      let endObj = latin1.indexOf("endobj", off);
      if (endObj < 0) endObj = latin1.length;
      const stmPos = latin1.indexOf("stream", off);
      const res = { dictText: "", streamBytes: null };
      if (stmPos > 0 && stmPos < endObj) {
        res.dictText = latin1.slice(off, stmPos).trim();
        let dStart = stmPos + 6;
        if (u8[dStart] === 13) dStart++;
        if (u8[dStart] === 10) dStart++;
        let dEnd = latin1.lastIndexOf("endstream", endObj);
        if (dEnd < dStart) dEnd = endObj;
        while (dEnd > dStart && (u8[dEnd - 1] === 10 || u8[dEnd - 1] === 13)) dEnd--;
        const raw = u8.subarray(dStart, dEnd);
        const isFlate = res.dictText.indexOf("/FlateDecode") !== -1;
        const isDct = res.dictText.indexOf("/DCTDecode") !== -1;
        if (isFlate && !isDct) {
          let dec = await zlibDecompress(raw);
          const pred = getInt(res.dictText, "Predictor", 1);
          if (pred >= 10) dec = undoPngPredictor(dec, getInt(res.dictText, "Columns", 1), getInt(res.dictText, "Colors", 1), getInt(res.dictText, "BitsPerComponent", 8));
          res.streamBytes = dec;
        } else {
          res.streamBytes = raw;
        }
      } else {
        res.dictText = latin1.slice(off, endObj).trim();
      }
      cache.set(id, res);
      return res;
    }

    // Expand /ObjStm compressed object streams
    for (const [id, off] of objOffsets.entries()) {
      if (latin1.slice(off, off + 320).indexOf("/ObjStm") !== -1) {
        try {
          const stm = await getObject(id);
          if (!stm || !stm.streamBytes) continue;
          const first = getInt(stm.dictText, "First", -1);
          const n = getInt(stm.dictText, "N", 0);
          if (first < 0 || n <= 0 || first >= stm.streamBytes.length) continue;
          const hdr = bytesToLatin1(stm.streamBytes, 0, first).trim().split(/\s+/);
          const entries = [];
          for (let i = 0; i + 1 < hdr.length && entries.length < n; i += 2) {
            entries.push([parseInt(hdr[i], 10), first + parseInt(hdr[i + 1], 10)]);
          }
          const body = bytesToLatin1(stm.streamBytes);
          for (let i = 0; i < entries.length; i++) {
            const st = entries[i][1], en = (i + 1 < entries.length) ? entries[i + 1][1] : body.length;
            if (st >= 0 && en > st) cache.set(entries[i][0], { dictText: body.slice(st, en).trim(), streamBytes: null });
          }
        } catch (e) { /* ignore */ }
      }
    }

    async function resolveDictText(parent, key) {
      const r = getRef(parent, key);
      if (r > 0) { const o = await getObject(r); return o ? o.dictText : ""; }
      return extractSubDict(parent, key);
    }

    // Find page IDs via Catalog -> Pages tree
    let pagesRoot = -1;
    for (const id of objOffsets.keys()) {
      const o = await getObject(id);
      if (o && /\/Type\s*\/Catalog\b/.test(o.dictText)) { pagesRoot = getRef(o.dictText, "Pages"); if (pagesRoot > 0) break; }
    }
    if (pagesRoot < 0) {
      for (const [, o] of cache.entries()) {
        if (/\/Type\s*\/Catalog\b/.test(o.dictText)) { pagesRoot = getRef(o.dictText, "Pages"); if (pagesRoot > 0) break; }
      }
    }
    const pageIds = [], visited = new Set();
    async function collectPages(nid) {
      if (nid <= 0 || visited.has(nid)) return;
      visited.add(nid);
      const o = await getObject(nid);
      if (!o) return;
      if (/\/Type\s*\/Page(?!s)\b/.test(o.dictText)) { pageIds.push(nid); return; }
      let kids = extractArray(o.dictText, "Kids");
      if (!kids) { const kr = getRef(o.dictText, "Kids"); if (kr > 0) { const ko = await getObject(kr); if (ko) kids = ko.dictText; } }
      const rxR = /(\d+)\s+\d+\s+R/g; let rm;
      while ((rm = rxR.exec(kids || "")) !== null) await collectPages(parseInt(rm[1], 10));
    }
    if (pagesRoot > 0) await collectPages(pagesRoot);

    function hexToUtf16(hex) {
      let h = String(hex || "").replace(/\s+/g, "");
      if (h.length % 2 !== 0) h += "0";
      if (h.length === 2) return String.fromCharCode(parseInt(h, 16));
      let out = "";
      for (let i = 0; i + 3 < h.length; i += 4) {
        const c = parseInt(h.slice(i, i + 4), 16);
        if (c > 0) out += String.fromCharCode(c);
      }
      return out;
    }

    function parseCMap(txt) {
      const cm = { map1: new Map(), map2: new Map(), codeByteLen: 2 };
      const cs = /begincodespacerange([\s\S]*?)endcodespacerange/.exec(txt);
      if (cs) { const hm = /<([0-9A-Fa-f]+)>/.exec(cs[1]); if (hm) cm.codeByteLen = hm[1].length <= 2 ? 1 : 2; }
      const rxCharBlk = /beginbfchar([\s\S]*?)endbfchar/g; let bm;
      while ((bm = rxCharBlk.exec(txt)) !== null) {
        const rxP = /<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>/g; let pm;
        while ((pm = rxP.exec(bm[1])) !== null) {
          const src = parseInt(pm[1], 16), dst = hexToUtf16(pm[2]);
          if (pm[1].length <= 2) cm.map1.set(src, dst); else cm.map2.set(src, dst);
        }
      }
      const rxRngBlk = /beginbfrange([\s\S]*?)endbfrange/g; let rm;
      while ((rm = rxRngBlk.exec(txt)) !== null) {
        const rxR = /<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>\s*(?:<([0-9A-Fa-f]+)>|\[([^\]]+)\])/g; let m;
        while ((m = rxR.exec(rm[1])) !== null) {
          const lo = parseInt(m[1], 16), hi = Math.min(lo + 4096, parseInt(m[2], 16)), is1 = m[1].length <= 2;
          if (m[3]) {
            const dh = m[3];
            if (dh.length === 4) {
              const baseU = parseInt(dh, 16);
              for (let k = lo; k <= hi; k++) (is1 ? cm.map1 : cm.map2).set(k, String.fromCharCode(baseU + (k - lo)));
            } else if (dh.length >= 8) {
              const pre = hexToUtf16(dh.slice(0, -4)), lastU = parseInt(dh.slice(-4), 16);
              for (let k = lo; k <= hi; k++) (is1 ? cm.map1 : cm.map2).set(k, pre + String.fromCharCode(lastU + (k - lo)));
            }
          } else if (m[4]) {
            const rxH = /<([0-9A-Fa-f]+)>/g; let hm, idx = 0;
            while ((hm = rxH.exec(m[4])) !== null && (lo + idx) <= hi) {
              (is1 ? cm.map1 : cm.map2).set(lo + idx, hexToUtf16(hm[1])); idx++;
            }
          }
        }
      }
      return cm;
    }

    function decodeCMap(cm, raw) {
      let sb = "", i = 0;
      while (i < raw.length) {
        if (cm.codeByteLen === 2 && i + 1 < raw.length) {
          const k2 = (raw[i] << 8) | raw[i + 1];
          if (cm.map2.has(k2)) { sb += cm.map2.get(k2); i += 2; continue; }
        }
        const k1 = raw[i];
        if (cm.map1.has(k1)) { sb += cm.map1.get(k1); i++; continue; }
        if (cm.codeByteLen === 2 && i + 1 < raw.length) { const k2 = (raw[i] << 8) | raw[i + 1]; if (k2 >= 32) sb += String.fromCharCode(k2); i += 2; }
        else { if (k1 >= 32 && k1 < 127) sb += String.fromCharCode(k1); i++; }
      }
      return sb;
    }

    function tokenize(cs) {
      const toks = []; let i = 0, len = cs.length;
      while (i < len) {
        const c = cs[i];
        if (c <= " ") { i++; continue; }
        if (c === "%") { while (i < len && cs[i] !== "\n" && cs[i] !== "\r") i++; continue; }
        if (c === "(") {
          let st = i, d = 0;
          while (i < len) {
            if (cs[i] === "\\" && i + 1 < len) { i += 2; continue; }
            if (cs[i] === "(") d++; else if (cs[i] === ")") { d--; if (d === 0) { i++; break; } }
            i++;
          }
          toks.push(cs.slice(st, i)); continue;
        }
        if (c === "<") {
          if (cs[i + 1] === "<") {
            let st = i, d = 0;
            while (i + 1 < len) {
              if (cs[i] === "<" && cs[i + 1] === "<") { d++; i += 2; continue; }
              if (cs[i] === ">" && cs[i + 1] === ">") { d--; i += 2; if (d === 0) break; continue; }
              if (cs[i] === "(") { let pd = 0; while (i < len) { if (cs[i] === "\\" && i + 1 < len) { i += 2; continue; } if (cs[i] === "(") pd++; else if (cs[i] === ")") { pd--; if (pd === 0) { i++; break; } } i++; } continue; }
              i++;
            }
            toks.push(cs.slice(st, i)); continue;
          }
          const st = i, cl = cs.indexOf(">", i + 1); i = cl >= 0 ? cl + 1 : len;
          toks.push(cs.slice(st, i)); continue;
        }
        if (c === "[") {
          let st = i, d = 0;
          while (i < len) {
            if (cs[i] === "(") { let pd = 0; while (i < len) { if (cs[i] === "\\" && i + 1 < len) { i += 2; continue; } if (cs[i] === "(") pd++; else if (cs[i] === ")") { pd--; if (pd === 0) { i++; break; } } i++; } continue; }
            if (cs[i] === "<" && cs[i + 1] !== "<") { const cl = cs.indexOf(">", i + 1); i = cl >= 0 ? cl + 1 : len; continue; }
            if (cs[i] === "[") d++; else if (cs[i] === "]") { d--; if (d === 0) { i++; break; } }
            i++;
          }
          toks.push(cs.slice(st, i)); continue;
        }
        if (c === "/") {
          const st = i++; while (i < len && cs[i] > " " && "()<>[]{}/%".indexOf(cs[i]) === -1) i++;
          toks.push(cs.slice(st, i)); continue;
        }
        const st = i++; while (i < len && cs[i] > " " && "()<>[]{}/%".indexOf(cs[i]) === -1) i++;
        toks.push(cs.slice(st, i));
      }
      return toks;
    }

    async function loadFonts(resDict) {
      const map = new Map();
      const fd = await resolveDictText(resDict, "Font");
      const rx = /\/([^\s/<>\[\]\(\)]+)\s+(\d+)\s+\d+\s+R\b/g; let m;
      while ((m = rx.exec(fd || "")) !== null) {
        const key = "/" + m[1], fo = await getObject(parseInt(m[2], 10));
        if (!fo) continue;
        const bfM = /\/BaseFont\s*\/([^\s/<>\[\]]+)/.exec(fo.dictText);
        const bf = bfM ? bfM[1] : "";
        const info = {
          baseFont: bf,
          isBold: /bold|muol|moul/i.test(bf),
          isItalic: /italic|oblique/i.test(bf),
          isMoul: /muol|moul/i.test(bf),
          cmap: null,
          widths: new Map(),
          defaultWidth: 1000
        };
        const tuR = getRef(fo.dictText, "ToUnicode");
        if (tuR > 0) { const tuo = await getObject(tuR); if (tuo && tuo.streamBytes) info.cmap = parseCMap(bytesToLatin1(tuo.streamBytes)); }
        // Load /W or /Widths
        const desc = extractArray(fo.dictText, "DescendantFonts");
        const dm = /(\d+)\s+\d+\s+R/.exec(desc || "");
        if (dm) {
          const cid = await getObject(parseInt(dm[1], 10));
          if (cid) {
            info.defaultWidth = getInt(cid.dictText, "DW", 1000);
            let wa = extractArray(cid.dictText, "W");
            if (!wa) { const wr = getRef(cid.dictText, "W"); if (wr > 0) { const wo = await getObject(wr); if (wo) wa = wo.dictText; } }
            if (wa && wa.length >= 2) {
              const wt = tokenize(wa.slice(1, -1));
              let k = 0;
              while (k + 1 < wt.length) {
                const cf = parseInt(wt[k], 10);
                if (isNaN(cf)) { k++; continue; }
                if (wt[k + 1][0] === "[") {
                  const nums = wt[k + 1].match(/-?\d+(?:\.\d+)?/g) || [];
                  for (let j = 0; j < nums.length; j++) info.widths.set(cf + j, parseFloat(nums[j]));
                  k += 2;
                } else if (k + 2 < wt.length) {
                  const cl = parseInt(wt[k + 1], 10), wv = parseFloat(wt[k + 2]);
                  if (!isNaN(cl) && cl - cf <= 4096) for (let c = cf; c <= cl; c++) info.widths.set(c, wv);
                  k += 3;
                } else break;
              }
            }
          }
        } else {
          const fc = getInt(fo.dictText, "FirstChar", -1);
          let wa = extractArray(fo.dictText, "Widths");
          if (!wa) { const wr = getRef(fo.dictText, "Widths"); if (wr > 0) { const wo = await getObject(wr); if (wo) wa = wo.dictText; } }
          if (fc >= 0 && wa) {
            const nums = wa.match(/-?\d+(?:\.\d+)?/g) || [];
            for (let j = 0; j < nums.length; j++) info.widths.set(fc + j, parseFloat(nums[j]));
          }
        }
        map.set(key, info);
      }
      return map;
    }

    async function loadXObjects(resDict) {
      const map = new Map();
      const xd = await resolveDictText(resDict, "XObject");
      const rx = /\/([^\s/<>\[\]\(\)]+)\s+(\d+)\s+\d+\s+R\b/g; let m;
      while ((m = rx.exec(xd || "")) !== null) map.set("/" + m[1], parseInt(m[2], 10));
      return map;
    }

    function parseLitOrHex(tok) {
      if (!tok) return new Uint8Array(0);
      if (tok[0] === "<" && tok[tok.length - 1] === ">") {
        let h = tok.slice(1, -1).replace(/\s+/g, "");
        if (h.length % 2 !== 0) h += "0";
        const out = new Uint8Array(h.length / 2);
        for (let i = 0; i < out.length; i++) out[i] = parseInt(h.slice(i * 2, i * 2 + 2), 16);
        return out;
      }
      if (tok[0] === "(" && tok[tok.length - 1] === ")") {
        const arr = [];
        for (let i = 1; i < tok.length - 1; i++) {
          let c = tok[i];
          if (c === "\\" && i + 1 < tok.length - 1) {
            i++; const nc = tok[i];
            if (nc === "n") arr.push(10); else if (nc === "r") arr.push(13); else if (nc === "t") arr.push(9);
            else if (nc >= "0" && nc <= "7") {
              let oct = parseInt(nc, 8);
              for (let d = 0; d < 2 && i + 1 < tok.length - 1 && tok[i + 1] >= "0" && tok[i + 1] <= "7"; d++) { i++; oct = oct * 8 + parseInt(tok[i], 8); }
              arr.push(oct & 0xFF);
            } else arr.push(nc.charCodeAt(0) & 0xFF);
          } else arr.push(c.charCodeAt(0) & 0xFF);
        }
        return new Uint8Array(arr);
      }
      return new Uint8Array(0);
    }

    function mulMat(a, b) {
      return [
        a[0] * b[0] + a[1] * b[2], a[0] * b[1] + a[1] * b[3],
        a[2] * b[0] + a[3] * b[2], a[2] * b[1] + a[3] * b[3],
        a[4] * b[0] + a[5] * b[2] + b[4], a[4] * b[1] + a[5] * b[3] + b[5]
      ];
    }
    function rgbHex(r, g, b) {
      const h = (v) => Math.max(0, Math.min(255, Math.round(v * 255))).toString(16).padStart(2, "0").toUpperCase();
      return h(r) + h(g) + h(b);
    }

    // Minimal PNG encoder for FlateDecode RGB/Gray PDF images (works in both Safari & Node!)
    function encodePngRgba(w, h, rgba) {
      const raw = new Uint8Array(h * (1 + w * 4));
      for (let y = 0; y < h; y++) {
        raw[y * (1 + w * 4)] = 0;
        raw.set(rgba.subarray(y * w * 4, (y + 1) * w * 4), y * (1 + w * 4) + 1);
      }
      // Uncompressed zlib blocks (RFC 1950 + stored DEFLATE blocks) — 100% pure JS, zero deps!
      const blocks = [];
      let pos = 0;
      while (pos < raw.length) {
        const sz = Math.min(65535, raw.length - pos);
        const last = (pos + sz >= raw.length) ? 1 : 0;
        const blk = new Uint8Array(5 + sz);
        blk[0] = last; blk[1] = sz & 0xFF; blk[2] = (sz >> 8) & 0xFF;
        blk[3] = (~sz) & 0xFF; blk[4] = ((~sz) >> 8) & 0xFF;
        blk.set(raw.subarray(pos, pos + sz), 5);
        blocks.push(blk); pos += sz;
      }
      let s1 = 1, s2 = 0;
      for (let i = 0; i < raw.length; i++) { s1 = (s1 + raw[i]) % 65521; s2 = (s2 + s1) % 65521; }
      const adler = ((s2 << 16) | s1) >>> 0;
      const zLen = 2 + blocks.reduce((a, b) => a + b.length, 0) + 4;
      const zData = new Uint8Array(zLen);
      zData[0] = 0x78; zData[1] = 0x01;
      let zp = 2;
      for (const b of blocks) { zData.set(b, zp); zp += b.length; }
      zData[zp] = (adler >>> 24) & 0xFF; zData[zp + 1] = (adler >>> 16) & 0xFF; zData[zp + 2] = (adler >>> 8) & 0xFF; zData[zp + 3] = adler & 0xFF;

      const crcT = new Uint32Array(256);
      for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1); crcT[n] = c >>> 0; }
      const chunk = (type, data) => {
        const out = new Uint8Array(12 + data.length);
        const dv = new DataView(out.buffer);
        dv.setUint32(0, data.length, false);
        for (let i = 0; i < 4; i++) out[4 + i] = type.charCodeAt(i);
        out.set(data, 8);
        let c = 0xFFFFFFFF;
        for (let i = 4; i < 8 + data.length; i++) c = crcT[(c ^ out[i]) & 0xFF] ^ (c >>> 8);
        dv.setUint32(8 + data.length, (c ^ 0xFFFFFFFF) >>> 0, false);
        return out;
      };
      const ihdr = new Uint8Array(13);
      const idv = new DataView(ihdr.buffer);
      idv.setUint32(0, w, false); idv.setUint32(4, h, false);
      ihdr[8] = 8; ihdr[9] = 6; // 8-bit RGBA
      const sig = new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10]);
      const c1 = chunk("IHDR", ihdr), c2 = chunk("IDAT", zData), c3 = chunk("IEND", new Uint8Array(0));
      const png = new Uint8Array(sig.length + c1.length + c2.length + c3.length);
      let p = 0; for (const part of [sig, c1, c2, c3]) { png.set(part, p); p += part.length; }
      return png;
    }

    async function extractImage(imgObj) {
      if (!imgObj || !imgObj.streamBytes || imgObj.streamBytes.length < 16) return null;
      if (imgObj.dictText.indexOf("/DCTDecode") !== -1) return { ext: "jpg", bytes: imgObj.streamBytes };
      const w = getInt(imgObj.dictText, "Width", 0), h = getInt(imgObj.dictText, "Height", 0), bpc = getInt(imgObj.dictText, "BitsPerComponent", 8);
      if (w <= 2 || h <= 2 || w > 3000 || h > 3000 || bpc !== 8) return null;
      const isRgb = imgObj.dictText.indexOf("/DeviceRGB") !== -1 || imgObj.streamBytes.length >= w * h * 3;
      const isGray = !isRgb && (imgObj.dictText.indexOf("/DeviceGray") !== -1 || imgObj.streamBytes.length >= w * h);
      if (!isRgb && !isGray) return null;
      let smask = null;
      const smr = getRef(imgObj.dictText, "SMask");
      if (smr > 0) { const smo = await getObject(smr); if (smo && smo.streamBytes && smo.streamBytes.length >= w * h) smask = smo.streamBytes; }
      const rgba = new Uint8Array(w * h * 4);
      const src = imgObj.streamBytes;
      for (let i = 0; i < w * h; i++) {
        if (isRgb) { rgba[i * 4] = src[i * 3] || 0; rgba[i * 4 + 1] = src[i * 3 + 1] || 0; rgba[i * 4 + 2] = src[i * 3 + 2] || 0; }
        else { const g = src[i] || 0; rgba[i * 4] = g; rgba[i * 4 + 1] = g; rgba[i * 4 + 2] = g; }
        rgba[i * 4 + 3] = smask ? smask[i] : 255;
      }
      return { ext: "png", bytes: encodePngRgba(w, h, rgba) };
    }

    async function interpretStream(cs, fonts, xobjs, page, gs, depth) {
      if (!cs || depth > 5) return;
      const toks = tokenize(cs);
      const stack = [];
      let tm = [1, 0, 0, 1, 0, 0], tlm = [1, 0, 0, 1, 0, 0];
      const ops = [], pendingRects = [], actStack = [];
      let actEmitted = false, cpx = 0, cpy = 0;

      function measureEm(fi, raw) {
        if (!fi || !raw.length) return 0;
        const step = (fi.cmap && fi.cmap.codeByteLen === 2) ? 2 : 1;
        let sum = 0;
        for (let i = 0; i < raw.length; ) {
          let code;
          if (step === 2 && i + 1 < raw.length) { code = (raw[i] << 8) | raw[i + 1]; i += 2; }
          else { code = raw[i]; i++; }
          sum += fi.widths.has(code) ? fi.widths.get(code) : fi.defaultWidth;
        }
        return sum / 1000;
      }

      function decodeTok(tok) {
        const raw = parseLitOrHex(tok);
        const fi = fonts.get(gs.fontKey);
        if (fi) {
          const text = fi.cmap ? decodeCMap(fi.cmap, raw) : bytesToLatin1(raw);
          return { text, em: measureEm(fi, raw) };
        }
        return { text: bytesToLatin1(raw), em: 0 };
      }

      function emitText(txt, emWidth) {
        if (!txt) return;
        const full = mulMat(tm, gs.ctm);
        const sx = Math.hypot(full[0], full[1]), sy = Math.hypot(full[2], full[3]);
        const effSY = Math.max(0.1, sy > 0.01 ? sy : sx);
        const effSX = Math.max(0.1, sx > 0.01 ? sx : sy);
        let effSz = gs.fontSize * effSY;
        if (effSz < 4) effSz = 10; if (effSz > 72) effSz = 36;
        const px = full[4], py = page.heightPt - full[5];
        const exactW = emWidth > 0 ? (emWidth * gs.fontSize * effSX) : 0;
        // Advance PDF text matrix tm horizontally (ISO 32000 §9.4.4)!
        if (emWidth > 0) {
          const adv = emWidth * gs.fontSize;
          tm[4] += adv * tm[0]; tm[5] += adv * tm[1];
        }
        const fi = fonts.get(gs.fontKey);
        page.spans.push({
          x: px, y: py, w: exactW, fontSize: Math.round(effSz * 10) / 10,
          text: txt, fontName: fi ? fi.baseFont : "",
          isBold: !!(fi && fi.isBold), isItalic: !!(fi && fi.isItalic), isMoul: !!(fi && fi.isMoul),
          colorHex: gs.fillHex
        });
      }

      for (let ti = 0; ti < toks.length; ti++) {
        const tok = toks[ti], c0 = tok[0];
        const isOp = !(c0 === "(" || c0 === "<" || c0 === "[" || c0 === "/" || c0 === "-" || c0 === "+" || c0 === "." || (c0 >= "0" && c0 <= "9"));
        if (!isOp) { ops.push(tok); continue; }
        const oc = ops.length;
        if (tok === "q") stack.push({ ctm: gs.ctm.slice(), fillHex: gs.fillHex, strokeHex: gs.strokeHex, fontKey: gs.fontKey, fontSize: gs.fontSize, leading: gs.leading });
        else if (tok === "Q") { if (stack.length) gs = stack.pop(); }
        else if (tok === "cm" && oc >= 6) gs.ctm = mulMat(ops.slice(oc - 6).map(parseFloat), gs.ctm);
        else if (tok === "BT") { tm = [1, 0, 0, 1, 0, 0]; tlm = [1, 0, 0, 1, 0, 0]; }
        else if (tok === "Tf" && oc >= 2) { gs.fontKey = ops[oc - 2]; gs.fontSize = Math.abs(parseFloat(ops[oc - 1])) || 11; }
        else if (tok === "TL" && oc >= 1) gs.leading = parseFloat(ops[oc - 1]) || 14;
        else if (tok === "Tm" && oc >= 6) { tm = ops.slice(oc - 6).map(parseFloat); tlm = tm.slice(); }
        else if ((tok === "Td" || tok === "TD") && oc >= 2) {
          const tx = parseFloat(ops[oc - 2]) || 0, ty = parseFloat(ops[oc - 1]) || 0;
          if (tok === "TD") gs.leading = -ty;
          tlm = mulMat([1, 0, 0, 1, tx, ty], tlm); tm = tlm.slice();
        } else if (tok === "T*") { tlm = mulMat([1, 0, 0, 1, 0, -gs.leading], tlm); tm = tlm.slice(); }
        else if (tok === "rg" && oc >= 3) gs.fillHex = rgbHex(parseFloat(ops[oc - 3]), parseFloat(ops[oc - 2]), parseFloat(ops[oc - 1]));
        else if (tok === "RG" && oc >= 3) gs.strokeHex = rgbHex(parseFloat(ops[oc - 3]), parseFloat(ops[oc - 2]), parseFloat(ops[oc - 1]));
        else if (tok === "g" && oc >= 1) { const gv = parseFloat(ops[oc - 1]); gs.fillHex = rgbHex(gv, gv, gv); }
        else if (tok === "G" && oc >= 1) { const gv = parseFloat(ops[oc - 1]); gs.strokeHex = rgbHex(gv, gv, gv); }
        else if (tok === "k" && oc >= 4) {
          const [c, m, y, k] = ops.slice(oc - 4).map(parseFloat);
          gs.fillHex = rgbHex((1 - c) * (1 - k), (1 - m) * (1 - k), (1 - y) * (1 - k));
        } else if (tok === "BDC" && oc >= 2) {
          const am = /\/ActualText\s*(\((?:\\.|[^\)])*\)|<[0-9A-Fa-f\s]*>)/.exec(ops[oc - 1]);
          let act = "";
          if (am) {
            const b = parseLitOrHex(am[1]);
            if (b.length >= 2 && b[0] === 0xFE && b[1] === 0xFF) { for (let j = 2; j + 1 < b.length; j += 2) act += String.fromCharCode((b[j] << 8) | b[j + 1]); }
            else act = new TextDecoder("utf-8").decode(b);
          }
          actStack.push(act); if (act) actEmitted = false;
        } else if (tok === "BMC") actStack.push("");
        else if (tok === "EMC") { if (actStack.length) actStack.pop(); actEmitted = false; }
        else if ((tok === "Tj" || tok === "'" || tok === "\"") && oc >= 1) {
          if (tok === "'" || tok === "\"") { tlm = mulMat([1, 0, 0, 1, 0, -gs.leading], tlm); tm = tlm.slice(); }
          const dw = decodeTok(ops[oc - 1]);
          const curAct = actStack.length ? actStack[actStack.length - 1] : "";
          if (curAct) { if (!actEmitted) { emitText(curAct, dw.em); actEmitted = true; } }
          else emitText(dw.text, dw.em);
        } else if (tok === "TJ" && oc >= 1) {
          const arr = ops[oc - 1]; let sb = "", totalEm = 0;
          if (arr.length >= 2 && arr[0] === "[") {
            const items = tokenize(arr.slice(1, -1));
            for (const it of items) {
              if (it[0] === "(" || it[0] === "<") { const dw = decodeTok(it); sb += dw.text; totalEm += dw.em; }
              else {
                const kern = parseFloat(it) || 0; totalEm -= kern / 1000;
                const pc = sb.length ? sb[sb.length - 1] : " ";
                if (!(pc >= "\u1780" && pc <= "\u17FF") && kern <= -450 && pc !== " ") sb += " ";
              }
            }
          }
          const curAct = actStack.length ? actStack[actStack.length - 1] : "";
          if (curAct) { if (!actEmitted) { emitText(curAct, totalEm); actEmitted = true; } }
          else emitText(sb, totalEm);
        } else if (tok === "re" && oc >= 4) {
          const [rx, ry, rw, rh] = ops.slice(oc - 4).map(parseFloat);
          const p1 = mulMat([1, 0, 0, 1, rx, ry], gs.ctm), p2 = mulMat([1, 0, 0, 1, rx + rw, ry + rh], gs.ctm);
          pendingRects.push({
            x: Math.min(p1[4], p2[4]), y: page.heightPt - Math.max(p1[5], p2[5]),
            w: Math.abs(p2[4] - p1[4]), h: Math.abs(p2[5] - p1[5]),
            fillHex: gs.fillHex, strokeHex: gs.strokeHex, hasFill: false, hasStroke: false
          });
        } else if (tok === "m" && oc >= 2) { cpx = parseFloat(ops[oc - 2]) || 0; cpy = parseFloat(ops[oc - 1]) || 0; }
        else if (tok === "l" && oc >= 2) {
          const nx = parseFloat(ops[oc - 2]) || 0, ny = parseFloat(ops[oc - 1]) || 0;
          const p1 = mulMat([1, 0, 0, 1, cpx, cpy], gs.ctm), p2 = mulMat([1, 0, 0, 1, nx, ny], gs.ctm);
          const dx = Math.abs(p2[4] - p1[4]), dy = Math.abs(p2[5] - p1[5]);
          if (dx > 20 || dy > 10) pendingRects.push({ x: Math.min(p1[4], p2[4]), y: page.heightPt - Math.max(p1[5], p2[5]), w: Math.max(1, dx), h: Math.max(1, dy), fillHex: gs.fillHex, strokeHex: gs.strokeHex });
          cpx = nx; cpy = ny;
        } else if (["f", "F", "f*", "S", "s", "B", "B*", "b", "b*"].indexOf(tok) !== -1) {
          const fill = ["f", "F", "f*", "B", "B*", "b", "b*"].indexOf(tok) !== -1;
          const stroke = ["S", "s", "B", "B*", "b", "b*"].indexOf(tok) !== -1;
          for (const r of pendingRects) { r.hasFill = fill; r.hasStroke = stroke; if (r.w > 5 && r.h > 0.5 && r.w < page.widthPt * 0.99) page.rects.push(r); }
          pendingRects.length = 0;
        } else if (tok === "n" || tok === "W" || tok === "W*") pendingRects.length = 0;
        else if (tok === "Do" && oc >= 1) {
          const xid = xobjs.get(ops[oc - 1]);
          if (xid) {
            const xo = await getObject(xid);
            if (xo && xo.dictText.indexOf("/Image") !== -1) {
              const im = await extractImage(xo);
              if (im) {
                const iw = Math.hypot(gs.ctm[0], gs.ctm[1]), ih = Math.hypot(gs.ctm[2], gs.ctm[3]);
                if (iw > 8 && ih > 8) page.images.push({ x: gs.ctm[4], y: Math.max(0, page.heightPt - (gs.ctm[5] + ih)), w: iw, h: ih, ext: im.ext, bytes: im.bytes });
              }
            } else if (xo && xo.dictText.indexOf("/Form") !== -1 && xo.streamBytes) {
              const sRes = await resolveDictText(xo.dictText, "Resources");
              const sF = sRes ? await loadFonts(sRes) : fonts;
              const sX = sRes ? await loadXObjects(sRes) : xobjs;
              await interpretStream(bytesToLatin1(xo.streamBytes), sF, sX, page, { ctm: gs.ctm.slice(), fillHex: gs.fillHex, strokeHex: gs.strokeHex, fontKey: gs.fontKey, fontSize: gs.fontSize, leading: gs.leading }, depth + 1);
            }
          }
        }
        ops.length = 0;
      }
    }

    const pages = [];
    for (const pid of pageIds) {
      const po = await getObject(pid);
      if (!po) continue;
      const page = { widthPt: 595.3, heightPt: 841.9, spans: [], rects: [], images: [] };
      let box = extractArray(po.dictText, "CropBox") || extractArray(po.dictText, "MediaBox");
      if (!box) { const pr = getRef(po.dictText, "Parent"); if (pr > 0) { const pao = await getObject(pr); if (pao) box = extractArray(pao.dictText, "MediaBox"); } }
      if (box) {
        const nums = (box.match(/-?\d+(?:\.\d+)?/g) || []).map(parseFloat);
        if (nums.length >= 4 && nums[2] - nums[0] > 100 && nums[3] - nums[1] > 100) { page.widthPt = nums[2] - nums[0]; page.heightPt = nums[3] - nums[1]; }
      }
      let resDict = await resolveDictText(po.dictText, "Resources");
      if (!resDict) { const pr = getRef(po.dictText, "Parent"); if (pr > 0) { const pao = await getObject(pr); if (pao) resDict = await resolveDictText(pao.dictText, "Resources"); } }
      const fonts = await loadFonts(resDict), xobjs = await loadXObjects(resDict);
      const chunks = [];
      const sc = getRef(po.dictText, "Contents");
      if (sc > 0) { const co = await getObject(sc); if (co && co.streamBytes) chunks.push(bytesToLatin1(co.streamBytes)); }
      else {
        const ca = extractArray(po.dictText, "Contents");
        const rxC = /(\d+)\s+\d+\s+R/g; let cm;
        while ((cm = rxC.exec(ca || "")) !== null) { const co = await getObject(parseInt(cm[1], 10)); if (co && co.streamBytes) chunks.push(bytesToLatin1(co.streamBytes)); }
      }
      await interpretStream(chunks.join("\n"), fonts, xobjs, page, { ctm: [1, 0, 0, 1, 0, 0], fillHex: "1E293B", strokeHex: "334155", fontKey: "", fontSize: 11, leading: 14 }, 0);
      pages.push(page);
    }
    return pages;
  }

  // ==================== 4. LAYOUT + TABLE + IMAGE -> OOXML DOCX BUILDER ====================
  function escXml(s) {
    return String(s || "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;").replace(/'/g, "&apos;");
  }

  function clusterVals(vals, tol) {
    if (!vals.length) return [];
    const s = vals.slice().sort((a, b) => a - b);
    const out = []; let sum = s[0], cnt = 1, anc = s[0];
    for (let i = 1; i < s.length; i++) {
      if (Math.abs(s[i] - anc) <= tol) { sum += s[i]; cnt++; }
      else { out.push(sum / cnt); anc = s[i]; sum = s[i]; cnt = 1; }
    }
    out.push(sum / cnt);
    return out;
  }

  function estSpanW(sp) {
    if (sp.w > 1) return sp.w;
    const kf = sp.isMoul ? 0.88 : 0.64; let w = 0;
    for (let i = 0; i < sp.text.length; i++) {
      const c = sp.text[i];
      if (c === "\u17D2") { i++; w += sp.fontSize * 0.08; }
      else if (c >= "\u17B7" && c <= "\u17D3") w += sp.fontSize * 0.04;
      else if (c >= "\u1780" && c <= "\u17FF") w += sp.fontSize * kf;
      else w += sp.fontSize * 0.54;
    }
    return w;
  }

  function buildVisualLines(spans, doRepair) {
    const sorted = spans.slice().sort((a, b) => (a.y - b.y) || (a.x - b.x));
    const lines = []; let totalRepairs = 0;
    for (const sp of sorted) {
      if (!sp.text) continue;
      let target = null; const tol = Math.max(3.5, sp.fontSize * 0.42);
      for (let i = lines.length - 1; i >= 0; i--) {
        if (Math.abs(lines[i].y - sp.y) <= tol) { target = lines[i]; break; }
        if (sp.y - lines[i].y > tol * 2) break;
      }
      if (!target) {
        target = { y: sp.y, minX: sp.x, maxX: sp.x + estSpanW(sp), fontSize: sp.fontSize, isBold: sp.isBold, isItalic: sp.isItalic, isMoul: sp.isMoul, colorHex: sp.colorHex, text: "", raw: [] };
        lines.push(target);
      }
      target.raw.push(sp);
    }
    for (const ln of lines) {
      ln.raw.sort((a, b) => a.x - b.x);
      const hasSpace = ln.raw.some((r) => r.text && r.text.indexOf(" ") !== -1);
      let sb = "", prevEnd = NaN, minX = Infinity, maxX = -Infinity;
      for (let i = 0; i < ln.raw.length; i++) {
        const sp = ln.raw[i], ew = estSpanW(sp);
        if (sp.x < minX) minX = sp.x;
        if (sp.x + ew > maxX) maxX = sp.x + ew;
        if (i > 0 && !isNaN(prevEnd)) {
          const gap = sp.x - prevEnd;
          const lc = sb.length ? sb[sb.length - 1] : " ", nc = sp.text[0] || " ";
          const bothKh = (lc >= "\u1780" && lc <= "\u17FF") && (nc >= "\u1780" && nc <= "\u17FF");
          const thresh = bothKh ? (hasSpace ? Math.max(14, sp.fontSize * 1.35) : Math.max(7.5, sp.fontSize * 0.78)) : Math.max(3.2, sp.fontSize * 0.34);
          if (gap > thresh && sb.length && lc !== " " && !sp.text.startsWith(" ")) sb += " ";
        }
        sb += sp.text;
        prevEnd = Math.max(isNaN(prevEnd) ? 0 : prevEnd, sp.x + ew);
      }
      let txt = sb.trim();
      if (doRepair) { const r = repairKhmerPdfText(txt); txt = r.text; totalRepairs += r.repairs; }
      ln.text = txt; ln.minX = isFinite(minX) ? minX : 50; ln.maxX = isFinite(maxX) ? maxX : 150;
    }
    return { lines: lines.filter((l) => l.text.length > 0), repairs: totalRepairs };
  }

  function detectTables(page, doRepair) {
    const consumed = new Set();
    if (page.rects.length < 4) return { tables: [], consumed, repairs: 0 };
    const cellRects = [], hLines = [], vLines = [];
    for (const r of page.rects) {
      if (r.h <= 3.5 && r.w >= 25) hLines.push(r);
      else if (r.w <= 3.5 && r.h >= 10) vLines.push(r);
      else if (r.w >= 18 && r.h >= 10 && r.h <= 180) cellRects.push(r);
    }
    const xs = [], ys = [];
    for (const r of cellRects) { xs.push(r.x, r.x + r.w); ys.push(r.y, r.y + r.h); }
    for (const r of hLines) { xs.push(r.x, r.x + r.w); ys.push(r.y); }
    for (const r of vLines) { xs.push(r.x); ys.push(r.y, r.y + r.h); }
    const colEdges = clusterVals(xs, 5), rowEdges = clusterVals(ys, 5);
    if (colEdges.length < 3 || rowEdges.length < 3) return { tables: [], consumed, repairs: 0 };
    const nR = rowEdges.length - 1, nC = colEdges.length - 1;
    if (nR > 60 || nC > 15) return { tables: [], consumed, repairs: 0 };

    const grid = Array.from({ length: nR }, () => Array.from({ length: nC }, () => []));
    const usedR = new Set(), usedC = new Set(), cand = [];
    for (const sp of page.spans) {
      const cy = sp.y - sp.fontSize * 0.3, cx = sp.x + 2;
      if (cx < colEdges[0] - 4 || cx > colEdges[nC] + 4 || cy < rowEdges[0] - 4 || cy > rowEdges[nR] + 4) continue;
      let rI = -1, cI = -1;
      for (let r = 0; r < nR; r++) if (cy >= rowEdges[r] - 3 && cy <= rowEdges[r + 1] + 3) { rI = r; break; }
      for (let c = 0; c < nC; c++) if (cx >= colEdges[c] - 3 && cx <= colEdges[c + 1] + 3) { cI = c; break; }
      if (rI >= 0 && cI >= 0) { grid[rI][cI].push(sp); usedR.add(rI); usedC.add(cI); cand.push(sp); }
    }
    if (usedR.size < 2 || usedC.size < 2 || cand.length < 3) return { tables: [], consumed, repairs: 0 };

    let totalRepairs = 0;
    const cells = [];
    for (let r = 0; r < nR; r++) {
      const row = [];
      for (let c = 0; c < nC; c++) {
        const mx = (colEdges[c] + colEdges[c + 1]) / 2, my = (rowEdges[r] + rowEdges[r + 1]) / 2;
        let bg = "";
        for (const cr of cellRects) {
          if (cr.hasFill && cr.fillHex && cr.fillHex !== "FFFFFF" && mx >= cr.x - 2 && mx <= cr.x + cr.w + 2 && my >= cr.y - 2 && my <= cr.y + cr.h + 2) { bg = cr.fillHex; break; }
        }
        const vl = buildVisualLines(grid[r][c], doRepair);
        totalRepairs += vl.repairs;
        const txt = vl.lines.map((l) => l.text).join("\n");
        const first = vl.lines[0];
        row.push({ text: txt, bg, fg: first ? first.colorHex : "1E293B", fontSize: first ? first.fontSize : 10.5, bold: !!(r === 0 && bg) || !!(first && first.isBold) });
      }
      cells.push(row);
    }
    for (const sp of cand) consumed.add(sp);
    return { tables: [{ topY: rowEdges[0], leftX: colEdges[0], rightX: colEdges[nC], colEdges, rowEdges, cells }], consumed, repairs: totalRepairs };
  }

  function buildStoreZip(entries) {
    const enc = typeof TextEncoder !== "undefined" ? new TextEncoder() : null;
    const toB = (d) => (d instanceof Uint8Array) ? d : (typeof Buffer !== "undefined" ? new Uint8Array(Buffer.from(String(d), "utf8")) : enc.encode(String(d)));
    const crcT = new Uint32Array(256);
    for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1); crcT[n] = c >>> 0; }
    const crc32 = (b) => { let c = 0xFFFFFFFF; for (let i = 0; i < b.length; i++) c = crcT[(c ^ b[i]) & 0xFF] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; };
    const locals = [], centrals = []; let off = 0;
    for (const e of entries) {
      const nb = toB(e.name), db = toB(e.data), crc = crc32(db);
      const lh = new Uint8Array(30 + nb.length), ldv = new DataView(lh.buffer);
      ldv.setUint32(0, 0x04034b50, true); ldv.setUint16(4, 20, true); ldv.setUint16(6, 0x0800, true);
      ldv.setUint32(14, crc, true); ldv.setUint32(18, db.length, true); ldv.setUint32(22, db.length, true); ldv.setUint16(26, nb.length, true);
      lh.set(nb, 30); locals.push(lh, db);
      const ch = new Uint8Array(46 + nb.length), cdv = new DataView(ch.buffer);
      cdv.setUint32(0, 0x02014b50, true); cdv.setUint16(4, 20, true); cdv.setUint16(6, 20, true); cdv.setUint16(8, 0x0800, true);
      cdv.setUint32(16, crc, true); cdv.setUint32(20, db.length, true); cdv.setUint32(24, db.length, true); cdv.setUint16(28, nb.length, true); cdv.setUint32(42, off, true);
      ch.set(nb, 46); centrals.push(ch); off += lh.length + db.length;
    }
    const cdSz = centrals.reduce((s, a) => s + a.length, 0);
    const eocd = new Uint8Array(22), edv = new DataView(eocd.buffer);
    edv.setUint32(0, 0x06054b50, true); edv.setUint16(8, entries.length, true); edv.setUint16(10, entries.length, true);
    edv.setUint32(12, cdSz, true); edv.setUint32(16, off, true);
    const out = new Uint8Array(off + cdSz + 22); let p = 0;
    for (const x of locals) { out.set(x, p); p += x.length; }
    for (const x of centrals) { out.set(x, p); p += x.length; }
    out.set(eocd, p); return out;
  }

  function bytesToBase64(bytes) {
    if (typeof Buffer !== "undefined") return Buffer.from(bytes).toString("base64");
    let bin = ""; for (let i = 0; i < bytes.length; i += 0x8000) bin += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
    return btoa(bin);
  }

  function buildRunXml(text, khFont, enFont, sizePt, bold, italic, colorHex, noProof) {
    const hpt = Math.max(14, Math.min(144, Math.round(sizePt * 2)));
    const clr = (colorHex && colorHex.length === 6) ? colorHex : "1E293B";
    return String(text || "").split("\n").map((seg, idx) =>
      (idx > 0 ? "<w:r><w:br/></w:r>" : "") +
      `<w:r><w:rPr><w:rFonts w:ascii="${escXml(enFont)}" w:hAnsi="${escXml(enFont)}" w:cs="${escXml(khFont)}"/>${bold ? "<w:b/><w:bCs/>" : ""}${italic ? "<w:i/><w:iCs/>" : ""}<w:color w:val="${clr}"/><w:sz w:val="${hpt}"/><w:szCs w:val="${hpt}"/>${noProof ? "<w:noProof/>" : ""}</w:rPr><w:t xml:space="preserve">${escXml(seg)}</w:t></w:r>`
    ).join("");
  }

  async function convertPdfBytesToDocx(pdfBytes, opts) {
    const o = Object.assign({
      repairKhmerUnicode: true, fixKhmerFonts: true, disableRedUnderlines: true, fixBrokenLineBreaks: true,
      khmerBodyFont: "Khmer OS Siemreap", khmerHeadingFont: "Khmer OS Muol Light"
    }, opts || {});
    const pages = await parsePdfBytes(pdfBytes);
    if (!pages.length) throw new Error("មិនអាចអានទំព័រ PDF បានទេ!");

    const pageW = pages[0].widthPt || 595.3, pageH = pages[0].heightPt || 841.9;
    const mL = 56.7, mR = 56.7, mT = 56.7, mB = 56.7, contentW = Math.max(200, pageW - mL - mR);
    let bodyXml = "", relsXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>';
    const media = []; let nextRel = 2, nextImg = 1, totalRepairs = 0, totalTables = 0, totalImages = 0, totalParas = 0, totalLb = 0, hasPng = false, hasJpg = false;

    for (let pi = 0; pi < pages.length; pi++) {
      if (pi > 0) bodyXml += '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
      const page = pages[pi];
      const dt = detectTables(page, o.repairKhmerUnicode);
      totalTables += dt.tables.length; totalRepairs += dt.repairs;
      const free = page.spans.filter((s) => !dt.consumed.has(s));
      const vl = buildVisualLines(free, o.repairKhmerUnicode);
      totalRepairs += vl.repairs;

      const merged = [];
      for (const cur of vl.lines) {
        if (o.fixBrokenLineBreaks && merged.length) {
          const prev = merged[merged.length - 1], dy = cur.y - prev.y;
          const pCtr = Math.abs(((prev.minX + prev.maxX) / 2) - pageW / 2) < 28 && (prev.maxX - prev.minX) < contentW * 0.78;
          const cCtr = Math.abs(((cur.minX + cur.maxX) / 2) - pageW / 2) < 28 && (cur.maxX - cur.minX) < contentW * 0.78;
          const sameSt = Math.abs(prev.fontSize - cur.fontSize) <= 0.8 && prev.isBold === cur.isBold && !prev.isMoul && !cur.isMoul;
          const closeY = dy > 2 && dy <= Math.max(22, prev.fontSize * 2.05);
          const wide = (prev.maxX - prev.minX) > contentW * 0.58;
          const lc = prev.text[prev.text.length - 1];
          const stop = /[។៕.?!:៖]/.test(lc);
          if (sameSt && closeY && !pCtr && !cCtr && wide && !stop) {
            const c0 = cur.text[0];
            const bothKh = (lc >= "\u1780" && lc <= "\u17FF") && (c0 >= "\u1780" && c0 <= "\u17FF");
            prev.text += (bothKh ? "" : " ") + cur.text; prev.maxX = Math.max(prev.maxX, cur.maxX); prev.y = cur.y; totalLb++;
            continue;
          }
        }
        merged.push(cur);
      }

      const blocks = [];
      for (const ln of merged) {
        let align = "left"; const sw = ln.maxX - ln.minX, mx = (ln.minX + ln.maxX) / 2;
        if (Math.abs(mx - pageW / 2) < 26 && sw < contentW * 0.80) align = "center";
        else if (ln.minX > pageW * 0.52 && sw < contentW * 0.50) align = "right";
        else if (sw > contentW * 0.82 && ln.text.length > 75) align = "both";
        blocks.push({ y: ln.y, kind: 0, ln, align });
      }
      for (const t of dt.tables) blocks.push({ y: t.topY, kind: 1, tbl: t });
      for (const im of page.images) blocks.push({ y: im.y, kind: 2, im });
      blocks.sort((a, b) => a.y - b.y);

      for (const b of blocks) {
        if (b.kind === 0) {
          totalParas++;
          const kf = b.ln.isMoul ? o.khmerHeadingFont : o.khmerBodyFont;
          const sa = (b.ln.fontSize >= 13.5 || b.ln.isMoul) ? 160 : 120;
          bodyXml += `<w:p><w:pPr><w:jc w:val="${b.align}"/><w:spacing w:before="0" w:after="${sa}" w:line="340" w:lineRule="auto"/></w:pPr>${buildRunXml(b.ln.text, kf, "Times New Roman", b.ln.fontSize, b.ln.isBold && !b.ln.isMoul, b.ln.isItalic, b.ln.colorHex, o.disableRedUnderlines)}</w:p>`;
        } else if (b.kind === 1) {
          const t = b.tbl, nC = t.colEdges.length - 1, tblPt = Math.max(100, t.rightX - t.leftX);
          const sc = tblPt > contentW ? (contentW / tblPt) : 1;
          const colTw = []; for (let c = 0; c < nC; c++) colTw.push(Math.max(400, Math.round((t.colEdges[c + 1] - t.colEdges[c]) * sc * 20)));
          bodyXml += `<w:tbl><w:tblPr><w:tblW w:w="${Math.round(tblPt * sc * 20)}" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblBorders><w:top w:val="single" w:sz="6" w:space="0" w:color="334155"/><w:left w:val="single" w:sz="6" w:space="0" w:color="334155"/><w:bottom w:val="single" w:sz="6" w:space="0" w:color="334155"/><w:right w:val="single" w:sz="6" w:space="0" w:color="334155"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="64748B"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="64748B"/></w:tblBorders><w:tblCellMar><w:top w:w="90" w:type="dxa"/><w:left w:w="120" w:type="dxa"/><w:bottom w:w="90" w:type="dxa"/><w:right w:w="120" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>${colTw.map((w) => `<w:gridCol w:w="${w}"/>`).join("")}</w:tblGrid>`;
          for (const row of t.cells) {
            bodyXml += "<w:tr>";
            for (let c = 0; c < row.length; c++) {
              const cell = row[c]; totalParas++;
              bodyXml += `<w:tc><w:tcPr><w:tcW w:w="${colTw[c]}" w:type="dxa"/>${cell.bg ? `<w:shd w:val="clear" w:color="auto" w:fill="${cell.bg}"/>` : ""}<w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr>${cell.text ? buildRunXml(cell.text, o.khmerBodyFont, "Times New Roman", cell.fontSize, cell.bold, false, cell.fg, o.disableRedUnderlines) : ""}</w:p></w:tc>`;
            }
            bodyXml += "</w:tr>";
          }
          bodyXml += '</w:tbl><w:p><w:pPr><w:spacing w:before="0" w:after="80"/></w:pPr></w:p>';
        } else if (b.kind === 2 && b.im && b.im.bytes) {
          const rId = "rId" + (nextRel++), num = nextImg++, ext = b.im.ext === "png" ? "png" : "jpg";
          if (ext === "png") hasPng = true; else hasJpg = true;
          const mName = "media/image" + num + "." + ext;
          media.push({ name: "word/" + mName, data: b.im.bytes });
          relsXml += `<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="${mName}"/>`;
          let dw = b.im.w, dh = b.im.h;
          if (dw > contentW) { const sc = contentW / dw; dw *= sc; dh *= sc; }
          if (dh > pageH - mT - mB - 20) { const sc = (pageH - mT - mB - 20) / dh; dw *= sc; dh *= sc; }
          const cx = Math.max(91440, Math.round(dw * 12700)), cy = Math.max(91440, Math.round(dh * 12700));
          const imAlign = Math.abs((b.im.x + b.im.w / 2) - pageW / 2) < 36 ? "center" : (b.im.x > pageW * 0.55 ? "right" : "left");
          bodyXml += `<w:p><w:pPr><w:jc w:val="${imAlign}"/><w:spacing w:before="40" w:after="100"/></w:pPr><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${num + 10}" name="PDF_IMG_${num}"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="${num + 10}" name="Image${num}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${rId}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;
          totalImages++;
        }
      }
    }
    relsXml += "</Relationships>";

    const docXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>${bodyXml}<w:sectPr><w:pgSz w:w="${Math.round(pageW * 20)}" w:h="${Math.round(pageH * 20)}"${pageW > pageH ? ' w:orient="landscape"' : ""}/><w:pgMar w:top="${Math.round(mT * 20)}" w:right="${Math.round(mR * 20)}" w:bottom="${Math.round(mB * 20)}" w:left="${Math.round(mL * 20)}" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`;
    const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="${escXml(o.khmerBodyFont)}"/><w:sz w:val="22"/><w:szCs w:val="22"/><w:noProof/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`;
    const ctXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${hasPng ? '<Default Extension="png" ContentType="image/png"/>' : ""}${hasJpg ? '<Default Extension="jpg" ContentType="image/jpeg"/>' : ""}<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`;
    const rootRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>';

    const zipBytes = buildStoreZip([
      { name: "[Content_Types].xml", data: ctXml },
      { name: "_rels/.rels", data: rootRels },
      { name: "word/_rels/document.xml.rels", data: relsXml },
      { name: "word/styles.xml", data: stylesXml },
      { name: "word/document.xml", data: docXml },
      ...media
    ]);

    return {
      docxBytes: zipBytes,
      docxBase64: bytesToBase64(zipBytes),
      pageCount: pages.length,
      paragraphCount: totalParas,
      tableCount: totalTables,
      imageCount: totalImages,
      khmerRepairs: totalRepairs,
      lineBreaksFixed: totalLb
    };
  }

  const api = { repairKhmerPdfText, parsePdfBytes, convertPdfBytesToDocx };
  global.VthoeurnPdfToDocxMac = api;
  if (typeof module !== "undefined" && module.exports) module.exports = api;
})(typeof window !== "undefined" ? window : globalThis);

}
