# -*- coding: utf-8 -*-
"""Build Recipe-for-Success.pptx from the deck content.

On-slide text goes on each slide; speaker notes go in the notes pane.
Image prompts are added at the bottom of the notes (and as a small caption) so
the presenter can paste them into Midjourney/DALL-E.
"""
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

# ---- palette ----
DARK = RGBColor(0x1A, 0x12, 0x0B)      # deep espresso
GOLD = RGBColor(0xE8, 0xA8, 0x3A)      # warm gold
CREAM = RGBColor(0xFB, 0xF3, 0xE4)     # cream text
ACCENT = RGBColor(0xE2, 0x6D, 0x3A)    # terracotta
MUTED = RGBColor(0xC9, 0xB8, 0xA0)     # muted caption

prs = Presentation()
prs.slide_width = Inches(13.333)   # 16:9
prs.slide_height = Inches(7.5)
SW, SH = prs.slide_width, prs.slide_height
BLANK = prs.slide_layouts[6]


def add_bg(slide, color=DARK):
    shp = slide.shapes.add_shape(1, 0, 0, SW, SH)  # rectangle
    shp.fill.solid()
    shp.fill.fore_color.rgb = color
    shp.line.fill.background()
    shp.shadow.inherit = False
    slide.shapes._spTree.remove(shp._element)
    slide.shapes._spTree.insert(2, shp._element)
    return shp


def add_accent_bar(slide):
    bar = slide.shapes.add_shape(1, 0, 0, Inches(0.18), SH)
    bar.fill.solid()
    bar.fill.fore_color.rgb = GOLD
    bar.line.fill.background()
    bar.shadow.inherit = False


def txt(slide, l, t, w, h):
    tb = slide.shapes.add_textbox(l, t, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    return tf


def set_run(r, text, size, color, bold=False, italic=False):
    r.text = text
    r.font.size = Pt(size)
    r.font.color.rgb = color
    r.font.bold = bold
    r.font.italic = italic
    r.font.name = "Calibri"


def set_notes(slide, notes, image_prompt=None):
    tf = slide.notes_slide.notes_text_frame
    tf.text = notes
    if image_prompt:
        p = tf.add_paragraph()
        p.text = ""
        p2 = tf.add_paragraph()
        p2.text = "IMAGE PROMPT: " + image_prompt


def content_slide(title, bullets, image_prompt, notes, kicker=None):
    s = prs.slides.add_slide(BLANK)
    add_bg(s)
    add_accent_bar(s)
    # kicker
    top = Inches(0.5)
    if kicker:
        ktf = txt(s, Inches(0.7), Inches(0.45), Inches(11.8), Inches(0.5))
        kr = ktf.paragraphs[0].add_run()
        set_run(kr, kicker.upper(), 14, ACCENT, bold=True)
        top = Inches(0.95)
    # title
    ttf = txt(s, Inches(0.7), top, Inches(12.0), Inches(1.3))
    tr = ttf.paragraphs[0].add_run()
    set_run(tr, title, 34, GOLD, bold=True)
    # bullets
    btf = txt(s, Inches(0.8), Inches(2.35), Inches(11.6), Inches(3.9))
    for i, b in enumerate(bullets):
        p = btf.paragraphs[0] if i == 0 else btf.add_paragraph()
        r = p.add_run()
        set_run(r, b, 22, CREAM)
        p.space_after = Pt(12)
    # image prompt caption
    if image_prompt:
        cap = txt(s, Inches(0.8), Inches(6.55), Inches(11.7), Inches(0.8))
        r = cap.paragraphs[0].add_run()
        short = image_prompt if len(image_prompt) < 150 else image_prompt[:147] + "..."
        set_run(r, "🎨 " + short, 11, MUTED, italic=True)
    set_notes(s, notes, image_prompt)
    return s


def title_slide(title, subtitle, tagline, image_prompt, notes):
    s = prs.slides.add_slide(BLANK)
    add_bg(s)
    # center band
    band = s.shapes.add_shape(1, 0, Inches(2.4), SW, Inches(2.7))
    band.fill.solid()
    band.fill.fore_color.rgb = RGBColor(0x2A, 0x1C, 0x10)
    band.line.fill.background()
    band.shadow.inherit = False
    ttf = txt(s, Inches(0.8), Inches(2.55), Inches(11.7), Inches(1.4))
    p = ttf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    set_run(p.add_run(), title, 48, GOLD, bold=True)
    stf = txt(s, Inches(0.8), Inches(3.85), Inches(11.7), Inches(0.7))
    p = stf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    set_run(p.add_run(), subtitle, 24, CREAM, italic=True)
    gtf = txt(s, Inches(0.8), Inches(4.55), Inches(11.7), Inches(0.6))
    p = gtf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    set_run(p.add_run(), tagline, 18, ACCENT, bold=True)
    set_notes(s, notes, image_prompt)
    return s


def table_slide(title, headers, rows, image_prompt, notes, kicker=None):
    s = prs.slides.add_slide(BLANK)
    add_bg(s); add_accent_bar(s)
    ttf = txt(s, Inches(0.7), Inches(0.5), Inches(12.0), Inches(1.0))
    set_run(ttf.paragraphs[0].add_run(), title, 34, GOLD, bold=True)
    nrows, ncols = len(rows) + 1, len(headers)
    gtbl = s.shapes.add_table(nrows, ncols, Inches(0.8), Inches(1.9),
                              Inches(11.7), Inches(4.6)).table
    for c, htext in enumerate(headers):
        cell = gtbl.cell(0, c)
        cell.text = htext
        cell.fill.solid(); cell.fill.fore_color.rgb = ACCENT
        for para in cell.text_frame.paragraphs:
            for r in para.runs:
                r.font.size = Pt(16); r.font.bold = True
                r.font.color.rgb = CREAM
    for ri, row in enumerate(rows, start=1):
        for c, val in enumerate(row):
            cell = gtbl.cell(ri, c)
            cell.text = val
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor(0x2A, 0x1C, 0x10) if ri % 2 else RGBColor(0x22, 0x16, 0x0C)
            for para in cell.text_frame.paragraphs:
                for r in para.runs:
                    r.font.size = Pt(15); r.font.color.rgb = CREAM
    set_notes(s, notes, image_prompt)
    return s


# ============ SLIDES ============
title_slide(
    "THE RECIPE FOR SUCCESS",
    "Safalta ni Recipe — kaem banaay?",
    "Mehnat  ×  Disha  ×  Sangat  ×  Ashirwad",
    "A dramatic empty white ceramic plate and a single silver spoon on a dark wooden kitchen table, a single warm spotlight from above, steam and golden sparkle hovering over the empty plate as if magic is about to be cooked. Cinematic, moody, ultra-detailed, shallow depth of field, 16:9.",
    "Namaste mitro! Jou cho aa plate? Ekdum khaali. Aaj na chefs TAME cho. Aaj aapne saathe maline evi vaangi banavishu je duniya na koi restaurant ma nathi madti — tamari safalta. Pan recipe hoy chhe, order hoy chhe. Ek pan ingredient bhulo, ne aakhi dish bagdi jaay. (Spoon thi plate par 'ting' karo.) Chalo cooking shuru kariye!")

content_slide(
    "Pehla Tali, Pachi Safalta",
    ["\U0001F44F Stand up. Clap once.",
     "\U0001F44F\U0001F44F\U0001F44F Now 50 claps — FULL SPEED, GO!",
     "Jya haath dukhe — tya thi champion shuru."],
    "A large auditorium of energetic teenage students mid-clap, motion blur on their hands, beams of warm stage light cutting across the crowd, confetti-like energy particles in the air, joyful chaotic motion. Cinematic, vibrant, high energy, 16:9.",
    "Badha ubha thai jao! Ek tali pado. Have 50 tali — full speed — GO! Ketlak 30 par j dhima padi gaya, haath dukhva laagya. Bas — e feeling, jya 'bas have' kehva mango cho — e j moment par success shuru thaay. Pehli 30 tali badha pade chhe. Champion 31 thi 50 ma bane chhe.",
    kicker="Opening Hook")

content_slide(
    "Char Ingredients, Ek Thali",
    ["\U0001F944 Mehnat (Hard Work) — the flour",
     "\U0001F9ED Disha (Right Direction) — the recipe card",
     "\U0001F91D Sangat (Good Company) — the kitchen team",
     "\U0001F64F Ashirwad (Blessing) — the secret masala"],
    "Four glowing ingredient jars lined up on a rustic kitchen shelf, each labeled with a small icon — a flour sack, a compass, two clasped hands, and a softly glowing diya lamp — warm cinematic lighting, cozy textured background, hyperdetailed still life, 16:9.",
    "Aaje aapni recipe ma char ingredients chhe. Order important chhe. Mehnat vagar kai nathi. Disha vagar mehnat vyarth. Sangat vagar safar ekla. Ashirwad e secret masala je badhu bandhi raakhe. Chalo — pehlo ingredient, Mehnat.",
    kicker="Roadmap")

# ---- Pillar 1 ----
content_slide(
    "Lot: Saav Saado, Pan Badha no Baap",
    ["Mehnat = the flour \U0001F33E",
     "Boring. Plain. Dusty.",
     "…pan ena vagar cake j nathi bantu."],
    "A close-up of plain white flour being sifted by hand onto a wooden surface, soft flour dust floating in a warm beam of kitchen light, simple and humble yet beautiful, macro photography, cinematic, 16:9.",
    "Mehnat recipe no sauthi boring ingredient chhe. E flour jevu — plain, dusty, koi excitement nahi. Koi Instagram par flour no photo nathi muktu. Pan lot vagar cake banej nahi. Je pan mota kaam thaya, neeche mehnat chhe j.",
    kicker="Ingredient 1 — Mehnat")

content_slide(
    "Rahul ane 14 Highlighters",
    ["Rahul nu plan: 14 colourful highlighter \U0001F58D",
     "3 navi notebook + glitter-pen timetable",
     "Status: '#StudyMode \U0001F4DA\U0001F525' → pachi 4 kalak ungh \U0001F634",
     "Timetable: 1st rank. Rahul: 38th."],
    "A messy student desk overflowing with brand-new colorful highlighters, glossy notebooks, and a beautifully decorated glitter timetable, while a teenage boy sleeps peacefully with his head on the desk, phone showing a study-mode selfie. Humorous, warm lighting, detailed, 16:9.",
    "Maro dost Rahul — top karvu hatu. To 14 rangbe-rangi highlighter laidha, 3 navi notebook, glitter pen thi ekdum sundar timetable. Status muki didhu '#StudyMode'. Ane pachi 4 kalak ungi gayo — 'planning bahu thaakavnaru chhe yaar'! Rahul e mehnat ne DECORATE karva ne mehnat KARVA ma confuse kari naakhyu. Timetable first, Rahul 38th. Highlighter thi marks nathi aavta — haath thi aave chhe.",
    kicker="Ingredient 1 — Mehnat")

content_slide(
    "13 Sikka ane Bija Young Sher",
    ["\U0001F466 Young Sachin: 1 coin on stumps, out thay to coin gayo",
     "Out na thayo → 13 coins jeetya, trophy karta vahala",
     "\U0001F3CF Tendulkar / ♟ young GM Gukesh / young achievers",
     "Roj, garmi ma — jyare badha ghar gaya, e nets ma rehyo."],
    "A young boy in cricket whites batting alone in a dusty net under a blazing afternoon sun, a single shiny coin balanced on top of the wooden stumps, sweat and determination on his face, golden dust in the air. Cinematic, nostalgic, inspiring, 16:9.",
    "Naano Sachin — coach stumps par sikko muktа, out thay to sikko bowler no, session bati jaay to Sachin no. E 13 sikka jeetya — trophy karta vahala, karan ke proof hata ke e badha karta vadhare mehnat kari, garmi ma, jyare bija ghar gaya. Aaje no Gukesh, 18 ni umare World Chess Champion — e pan roj ni mehnat. Umar nano, mehnat moti.",
    kicker="Ingredient 1 — Mehnat")

content_slide(
    "31-to-50 no Niyam",
    ["\U0001F3AF Takeaway: Mehnat boring chhe — pan base e j chhe",
     "✅ 31-to-50 Rule: jya quit karva mann thay, 20 min vadhu karo",
     "✅ 'Hours actually worked' no log raakho (planned nahi!)",
     "✅ 'Motivation aave pachi' → 'Karu, pachi motivation aave'"],
    "A glowing staircase made of open books rising into warm light, a small silhouetted student climbing past a give-up sign toward the brighter steps above. Symbolic, cinematic, inspiring, warm gold tones, 16:9.",
    "Mehnat exciting nathi pan e vagar kai nahi. Jya quit karva mann thay, 20 minute vadhu karo — e j 31-to-50. Ek log raakho 'ketla kalak kharekhar kaam karyu'. Sauthi moto change: 'motivation aave pachi study karish' nahi — 'study karu, pachi motivation aave chhe'. Pan ek trap chhe…",
    kicker="Ingredient 1 — Mehnat")

# ---- Pillar 2 ----
content_slide(
    "Aakhi Raat Hilesa Maryu… Dori To Bandhi J Hati",
    ["\U0001F4AA Aakhi raat hodi vali, pure taakat thi",
     "☀ Savaare joyu… tya j ne tya j!",
     "Dori dock thi chhodi j na hati.",
     "Effort no problem n'hoto — Disha no hato."],
    "A muscular man exhausted in a small wooden rowboat at sunrise, oars in hand, sweat dripping, but the boat is still tied to a dock by a thick rope. Soft golden dawn light over a calm misty lake, cinematic, symbolic, 16:9.",
    "Ek manas hodi vai rahyo — bahu strong. Aakhi raat, paseeno, snayu rade chhe, atakto nathi. Suraj ugyo, joyu ke ketlu door aavyo… ane ekdum tya j! Dock ni dori chhodi j na hati. Problem mehnat n'hoto — Disha hati. 100 km daudo, khovai j jao jo direction khotu.",
    kicker="Ingredient 2 — Disha")

content_slide(
    "Rohan ane Khoto Chapter",
    ["Rohan: geography test mate 6 kalak study \U0001F4DA",
     "South America ni dareek nadi gokhi naakhi \U0001F30E",
     "Test aavyo… Europe na capitals par \U0001F635",
     "Fastest runner. Wrong race."],
    "A diligent teenage boy surrounded by stacks of geography books and a giant map of South America on the wall, looking in horror at an exam paper titled European Capitals. Comedic shock expression, warm classroom light, detailed, 16:9.",
    "Rohan e geography test mate 6 kalak padhyu. South America ni ek-ek nadi gokhi naakhi. Test? Europe na capitals par! Rohan aalsu n'hoto — e marathon daudyo pan wrong direction ma. Sauthi fast runner, khoti race. 'Mehnat chhe ke nahi' nahi — 'sachi vaat par chhe ke nahi' e pucho.",
    kicker="Ingredient 2 — Disha")

content_slide(
    "62 ni Umare Chicken",
    ["Colonel Sanders: steamboat pilot, tyre salesman, railway worker",
     "Mehnat full, disha zero — decades of dead-ends",
     "\U0001F357 62 ni umare ek disha → KFC empire",
     "Same manas. Same mehnat. Disha mali → game palti."],
    "An elderly man in a white suit standing confidently in front of a glowing red-and-white fried chicken storefront at dusk, holding a single recipe card like a treasure, warm nostalgic lighting, cinematic, 16:9.",
    "Colonel Sanders — aakhi jindagi mehnat, pan disha zero, decades sudhi dead-end. 62 ni umare e badhi energy EK direction ma muki — fried chicken recipe — ne global empire banyu! Eej manas, eej mehnat. Je divse disha mali, badhu badli gayu. Disha sudharva kyarey moodu nathi.",
    kicker="Ingredient 2 — Disha")

content_slide(
    "Sunday no Rowing Check",
    ["\U0001F3AF Takeaway: 'Sachi vaat par mehnat karu chu?' e pucho",
     "✅ Ek specific goal lakho ('85+ in Maths', 'do well' nahi)",
     "✅ Every Sunday — Rowing Check: goal taraf gayo ke gol-gol?",
     "✅ Study pehla pucho: 'Aa mara sapna na test ma aavshe?'"],
    "A clear glowing compass resting on an open notebook with a single handwritten goal circled in red, soft desk lamp light, focused and calm mood, macro cinematic shot, 16:9.",
    "Fakt 'mehnat karu chu' nahi — 'sachi vaat par karu chu' e pucho. Ek specific goal lakho. Dar Sunday Rowing Check: aa week goal taraf gayo ke gol-gol firyo? Have lot ane recipe banne chhe. Pan recipe vanchya vagar, je e dish banavi chuke chhe ene baaju ma joiye — etle Sangat.",
    kicker="Ingredient 2 — Disha")

# ---- Pillar 3 ----
content_slide(
    "Tame Tamari Paanch Vyaktio",
    ["\U0001F91D Sangat = the kitchen team",
     "Je 5 loko saathe sauthi vadhu raho — tame emni average bano cho.",
     "Sara dost = booster rocket \U0001F680 | Khota dost = anchor ⚓"],
    "A diverse group of five teenage friends cooking together in a bright kitchen, laughing, passing ingredients, genuine teamwork and warmth, sunlight streaming through a window, candid cinematic moment, 16:9.",
    "Tame je 5 loko saathe sauthi vadhu samay gaalo cho, tame lagbhag emni average bani jao cho. Sangat ni asar agni jevi — saru kitchen team to khaano swadisht, kharab team to rasoi bagde. Sara dost booster rocket, khota dost anchor. Tamaru kitchen team kevu chhe?",
    kicker="Ingredient 3 — Sangat")

content_slide(
    "Kabir na Notes vs Aman ni Udaarta",
    ["Kabir = topper, pan notes ne national secret jem chhupave \U0001F512",
     "Exam pehla Kabir maando → koi ni notebook 'available' nahi \U0001F62C",
     "Aman = badha ne aape → exam day, 20 loko eне help kare",
     "Karma ni attendance 100% chhe."],
    "Split scene: one side a boy hunched hiding his notes alone in dim light; other side a smiling boy generously sharing notebooks with grateful classmates in warm light. Contrast, cinematic, storytelling, 16:9.",
    "Kabir topper, pan notes ne desh na rahasya jem sachavto. Jyare E exam pehla maando padyo ne notes joiti hati? Achanak koi ni 'available' n'hoti! Karma ni attendance 100%. Aman badha ne share karto — exam day, 20 loko khushi-khushi ENE help karva aavi gaya.",
    kicker="Ingredient 3 — Sangat")

content_slide(
    "Jodi je Itihaas Banave",
    ["\U0001F4B0 Warren Buffett + Charlie Munger — 60 varas ni jodi",
     "\U0001F4BB Gates + Allen → Microsoft | Page + Brin → Google",
     "\U0001F451 Chanakya + Chandragupta → ek samrajya",
     "Ek pan 'self-made' legend ekla nathi chadyo."],
    "Two silhouetted leaders standing side by side on a mountain summit at sunrise, one pointing toward the horizon, a sense of partnership and shared vision, epic warm light, cinematic wide shot, 16:9.",
    "Itihaas ni moti safalta-o jodi ma aavi. Buffett ekla nahi — Munger saathe 60 varas. Gates saathe Allen. Page ne Brin. Apno Chanakya — saamanya Chandragupta ne lai aakhu Maurya samrajya khadu karyu! Koi 'self-made' legend kharekhar ekla nathi chadyo. Saari sangat shodho — ane BANO.",
    kicker="Ingredient 3 — Sangat")

content_slide(
    "Tamaru Circle Audit Karo",
    ["\U0001F3AF Takeaway: Talent darwaajo khole; sangat 100 darwaaja kholave",
     "✅ Aa week ek concept struggling dost ne shikhvado",
     "✅ Radical thank-you: roj ek help karnar ne saachu thank you",
     "✅ Notes share karnar dost bano — table pehla banavi do"],
    "A warm dinner table being set with many chairs and glowing plates before guests arrive, soft evening light, a feeling of preparation and welcome, cinematic still life, 16:9.",
    "Talent tamne notice karave, pan sangat ane attitude nakki kare loko ketla darwaaja khole. Ek concept struggling dost ne shikhvado — tamne vadhu deep samjaai jashe. Roj ek ne saachu thank you. Notes share karnaro dost bano. Have traण ingredient thai gaya — ek invisible baaki…",
    kicker="Ingredient 3 — Sangat")

# ---- Pillar 4 ----
content_slide(
    "Je Dekhaay Nahi, Pan Badhu Bandhe",
    ["\U0001F64F Ashirwad = the secret masala",
     "Dekhaay nahi, kharidi na shakaay, udhaar na maange",
     "Pan ena vagar baaki badha ingredients vasi padi jaay.",
     "Gratitude + ma-baap-guru ni duaa"],
    "A softly glowing diya (oil lamp) on a dark surface casting warm light upward, gentle hands cupped around it in a gesture of receiving a blessing, sacred and peaceful atmosphere, subtle golden bokeh, cinematic, 16:9.",
    "Chotho ingredient — Ashirwad. Invisible chhe. Kharidi na shako, udhaar na lai shako. Pan ena vagar baaki badha vasi padi jaay. Ashirwad etle gratitude — ehsaas ke tame ekla nathi pahonchya. Ma-baap, shikshak, guru ni duaa — e energy chup-chaap kaam kare chhe.",
    kicker="Ingredient 4 — Ashirwad")

content_slide(
    "Tiffin, Teacher, ane Maa ni Duaa",
    ["\U0001F371 Roj subhe taiyaar thatu tiffin (kone banavyu, vichaaryu?)",
     "\U0001F468‍\U0001F3EB Je teacher e be vaar samjavyu, frustration vagar",
     "\U0001F64F Maa-papa ni e duaa je tame kyarey suni j nahi",
     "Tamari safalta ma keatla loko na haath chhe."],
    "A warm morning scene: a mother's hands packing a steel tiffin box in a cozy kitchen, soft sunrise light through the window, steam rising from fresh food, deeply nostalgic and tender, cinematic, 16:9.",
    "Vichaaro — roj subhe tiffin kone banavyu? Je teacher e be vaar samjavyu, gusso karya vagar? Ma-papa ni e duaa je tame kyarey suni j nahi? Aapni safalta ma fakt aapno haath nathi — ketlay loko na ashirwad chhe. Je aa samje, kyarey ahankaari nathi banta — ane evа loko ne duniya uppar lai jaay.",
    kicker="Ingredient 4 — Ashirwad")

content_slide(
    "Guru na Charane Itihaas Ghadayo",
    ["⚔ Shivaji Maharaj — Samarth Ramdas / Dadoji Konddev na sanskaar",
     "\U0001F531 Swami Vivekananda — Sri Ramakrishna Paramhansa na ashirwad",
     "Guru e fakt shikhavyu nahi — disha ane aatm-vishwaas aapyo.",
     "Vinamrata + krutagyata = sachu bal"],
    "A young warrior kneeling respectfully before a serene saintly guru under an ancient banyan tree at dawn, soft divine light filtering through the leaves, a moment of blessing and transmission of wisdom, epic and reverent, cinematic, 16:9.",
    "Chhatrapati Shivaji — mahaan yodhdha, pan pachhal Dadoji Konddev na sanskaar ane Samarth Ramdas no ashirwad. Swami Vivekananda kaheta ke badhu Sri Ramakrishna, eमna guru, na charane. Guru knowledge nahi — disha, aatm-vishwaas, ashirwad aape chhe. Vinamrata ane krutagyata e sachu bal.",
    kicker="Ingredient 4 — Ashirwad")

content_slide(
    "Roj Ek Aabhar",
    ["\U0001F3AF Takeaway: Jevu malyu te badhu ekla nathi kamayu",
     "✅ Roj ek vyakti ne saachu 'thank you' (radical thank-you)",
     "✅ Subhe ek vaat mate krutagyata — gratitude journal",
     "✅ Mota-o na charan sparshi ashirwad lyo — ego nahi, energy chhe"],
    "A teenager touching the feet of elderly grandparents in a warm sunlit doorway, the elders' hands raised gently in blessing, soft emotional morning light, tender Indian family moment, cinematic, 16:9.",
    "Jevu malyu te badhu ekla nathi kamayu. Roj ek ne saachu thank you. Roj subhe ek vaat mate krutagyata. Mota-o na ashirwad lyo — ego ni vaat nathi, energy chhe. Jyare namo cho, nબળા nathi banta — vadhu majboot banoo cho.",
    kicker="Ingredient 4 — Ashirwad")

# ---- Closing ----
content_slide(
    "Khaali Plate, Have Bhareli",
    ["\U0001F944 Mehnat — flour",
     "\U0001F9ED Disha — recipe",
     "\U0001F91D Sangat — kitchen team",
     "\U0001F64F Ashirwad — secret masala",
     "Alag-alag adhura. Saathe — unstoppable."],
    "The same white plate from the opening, now beautifully filled with a vibrant gourmet dish garnished with four distinct colorful elements, glowing under warm light, steam rising, a triumphant reveal. Cinematic, mouth-watering, 16:9.",
    "Aapne khaali plate thi shuru karyu. Have jou aapne shu banavyu — Mehnat, Disha, Sangat, Ashirwad. Ek-ek alag adhuro. Mehnat disha vagar vyarth. Disha sangat vagar ekli. Ashirwad vagar badhu vasi. Pan saathe — aa order ma — unstoppable.",
    kicker="Closing")

table_slide(
    "Recipe Card — Quick Recap",
    ["#", "Ingredient", "Yaad Rakhva ni Line"],
    [["1", "Mehnat", "Champion 31 thi 50 tali ma bane"],
     ["2", "Disha", "Aakhi raat vai, dori chhodi j nahi"],
     ["3", "Sangat", "Self-made legend ekla nathi chadyo"],
     ["4", "Ashirwad", "Jevu malyu, ekla nathi kamayu"]],
    "An elegant handwritten recipe card pinned to a rustic kitchen board with four numbered ingredients and small doodle icons beside each, warm cozy lighting, top-down flat lay, detailed, 16:9.",
    "Aa raho tamari recipe card — char lines, char ingredients. Phone ma utari lyo ke diary ma lakhi lyo. Jyare himmat haare, aa card kaadhjo.",
    kicker="Closing")

content_slide(
    "1% — Roj",
    ["1.00 ^ 365 = 1  (kai navu nahi → tya j)",
     "1.01 ^ 365 = 37.78  (roj 1% better → 37 ganaa!)",
     "Greatness ek heroic divse nahi — ek boring Tuesday e bane."],
    "A single small candle flame on day one transforming across a row into a brilliant blazing torch by day 365, a visual progression of compounding growth, dark background with warm glowing light trail, cinematic, 16:9.",
    "Bonus secret — aa recipe roj banavvi pade. 1.00 ne 365 var multiply karo, kai navu na karo, jawab 1. Pan 1.01 — roj 1% better — 365 divse 37.78! Tame 37 ganaa saara! Heroic divse thi nahi — nano, boring, repeat thato nirnay thi. Greatness ek Tuesday e bane, pachi beejo Tuesday.",
    kicker="Closing")

content_slide(
    "Kitchen Khulli Chhe",
    ["\U0001F468‍\U0001F373 Kitchen kyarey khaali n'hoti — TAME j chef hata",
     "Recipe tamari andar j hati",
     "Have jao — duniya e na chakhya hoy evu kaik banavo.",
     "Class dismissed. Kitchen open. \U0001F37D"],
    "A young chef silhouette standing in an open doorway of a glowing kitchen, looking out toward a bright sunrise horizon full of possibility, apron on, ready to begin, hopeful and cinematic, warm golden light, 16:9.",
    "(Opening ni khaali plate paachi haath ma lo.) Kitchen kyarey khaali n'hoti. TAME j sharu thi chef hata. Recipe tamari andar j hati. Have (plate audience taraf dharo) jao, ne duniya e kyarey na chakhya hoy evu kaik banavo. Class dismissed. Kitchen open!",
    kicker="Closing")

title_slide(
    "AABHAR!",
    "Mehnat karo. Disha rakho. Sari sangat banavo. Ashirwad lyo.",
    "— ne roj 1% better.",
    "A triumphant young person standing atop a mountain made of books, cricket bats, and kitchen tools, arms raised as a golden sunrise bursts over a fog-covered valley revealing a glowing city below. Epic, aspirational, cinematic wide shot, warm golden-hour light, hyperdetailed, 16:9.",
    "Aabhar badha ne. Yaad rakhjo — Mehnat karo, Disha rakho, Sari sangat banavo, ne Ashirwad levanu na bhulo. Roj 1% better. Tamari recipe ready chhe — have pakavi naakho. Jai Hind, best of luck!")

out = r"d:\Jay Rathod\Projects\presentation\Recipe-for-Success.pptx"
prs.save(out)
print("Saved:", out, "| slides:", len(prs.slides._sldIdLst))
