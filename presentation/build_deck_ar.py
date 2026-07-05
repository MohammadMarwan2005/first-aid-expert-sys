#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Build presentation/deck_ar.pptx — the Modern-Standard-Arabic twin of deck.pptx.

Post-processes the finished English deck (same 28 slides, same layout, same
click-entrance animations and vote hyperlinks — all preserved automatically):
  * every display string is translated via the TR dictionary below (run-level,
    so bold/mono emphasis inside a sentence survives);
  * translated paragraphs get rtl="1" (correct Arabic bidi + punctuation);
  * translated runs get a complex-script font (Noto Sans Arabic);
  * VERBATIM evidence stays in English by design: engine traces, code boxes,
    fact chips, node ids, @Rule wall, and the paper-chart facsimiles
    (they depict the English source document).

Regenerate:  python presentation/build_deck_ar.py
Input:  presentation/deck.pptx     Output: presentation/deck_ar.pptx
"""
import pathlib
import re
import sys

from pptx import Presentation
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn

HERE = pathlib.Path(__file__).parent
SRC = HERE / "deck.pptx"
OUT = HERE / "deck_ar.pptx"

AR_FONT = "Noto Sans Arabic"   # falls back gracefully if not installed
MONO = "Consolas"              # runs in this font = verbatim evidence, never touched

# ── strings kept in English on purpose (facsimiles, brands, names, API verbs) ──
KEEP = {
    "ResQRules", "FastAPI", "API",
    "M.GH", "M.SH", "M.JA", "M.Y.D", "M.Marwan", "M.M",
    "declare", "retract",
    "CF −1.0", "CF +0.2", "CF +0.6", "CF +1.0",
    # paper-chart facsimiles (they depict the English source document)
    "SARC SOP · CATASTROPHIC HEMORRHAGE · CHART #10",
    "Control of external bleeding: direct compression…",
    "Active bleeding?",
    "Second compression bandage on top of the first",
    "Installation of tourniquet…",
    "Urgent and safe transport…",
    "Installation of tourniquet. (Position: one palm's width above the wound…)",
    "gen_05 · jump",
}

TR = {
    # ═══ s01 — title ═══
    "A knowledge-based system that walks a first responder through Red Crescent "
    "emergency protocols — and reacts when the patient doesn't follow the flowchart.":
        "نظام مبني على المعرفة يقود المُسعف الأول عبر بروتوكولات الطوارئ في الهلال الأحمر — ويتفاعل حين لا يتبع المريضُ المخطط.",
    "Knowledge-Based Systems · course project · built on the Experta forward-chaining engine":
        "النظم المبنية على المعرفة · مشروع مقرر · مبني على محرك الاستدلال الأمامي Experta",
    "M.GH · M.SH · M.JA · M.Y.D · M.Marwan  —  supervised by Miss Omama":
        "M.GH · M.SH · M.JA · M.Y.D · M.Marwan — بإشراف Miss Omama",

    # ═══ s02 — the problem ═══
    "THE PROBLEM": "المشكلة",
    "The patient doesn't follow the flowchart": "المريض لا يتبع المخطط",
    "you are here…": "أنت هنا…",
    "but he just stopped breathing": "لكنه توقف عن التنفس للتوّ",
    "The Red Crescent SOP is ": "إجراءات الهلال الأحمر هي ",
    "12 paper flowcharts": "12 مخططاً ورقياً",
    " — expert, validated, and static.": " — خبيرة ومعتمَدة وجامدة.",
    "Under adrenaline, the responder must find the right chart, the right box, "
    "and follow the arrows correctly.":
        "تحت الأدرينالين، على المُسعف أن يجد المخطط الصحيح والصندوق الصحيح ويتبع الأسهم دون خطأ.",
    "Meanwhile the patient ": "في الأثناء ",
    "deteriorates mid-protocol": "يتدهور المريض في منتصف البروتوكول",
    " — a new life threat appears while you're inside another box.":
        " — يظهر تهديد جديد للحياة وأنت داخل صندوق آخر.",
    "Paper can't re-route. That gap is what we built.":
        "الورق لا يعيد التوجيه. هذه الفجوة هي ما بنيناه.",

    # ═══ s03 — what it is ═══
    "RESQRULES": "ResQRules",
    "Protocols as software that reacts": "بروتوكولات كبرمجيات تتفاعل",
    "Experta engine": "محرك Experta",
    "terminal Q&A · the reasoning": "سؤال وجواب في الطرفية · الاستدلال",
    "stable REST contract": "عقد REST مستقر",
    "Flutter app": "تطبيق Flutter",
    "bilingual EN/AR · in the field": "ثنائي اللغة EN/AR · في الميدان",
    "Field responders — guided, interruptible protocols":
        "مُسعفو الميدان — بروتوكولات موجَّهة قابلة للمقاطعة",
    "Trainees — safe practice": "المتدربون — تدريب آمن",
    "This room — a working KBS case study": "هذه القاعة — دراسة حالة عملية لنظام KBS",
    "5 protocols in scope: #1 assessment · #3 CPR adult · #7 choking · #8 airway · #10 hemorrhage":
        "5 بروتوكولات في النطاق: #1 التقييم · #3 إنعاش البالغين · #7 الاختناق · #8 المجرى الهوائي · #10 النزيف",

    # ═══ s04 — phases ═══
    "DOMAIN — HOW A PARAMEDIC THINKS": "المجال — كيف يفكر المُسعف",
    "Four assessment phases — and one structural exception":
        "أربع مراحل تقييم — واستثناء بنيوي واحد",
    "Preliminary — SSS": "التمهيدية — SSS",
    "Safety · Scene · Situation": "السلامة · المشهد · الموقف",
    "Primary": "الأوّلية",
    "AVPU + ABCDE: Airway · Breathing · Circulation · Disability · Expose":
        "AVPU + ABCDE: مجرى الهواء · التنفس · الدورة الدموية · العجز العصبي · الكشف",
    "Secondary": "الثانوية",
    "SAMPLER · OPQRST · GCS · PERRLA · vitals": "SAMPLER · OPQRST · GCS · PERRLA · العلامات الحيوية",
    "Continuous": "المستمرة",
    "Reassess & orient to the right care center": "إعادة التقييم والتوجيه إلى مركز الرعاية المناسب",
    "Life-threatening": "نزيف يهدد",
    "bleeding?  (gen_04)": "الحياة؟  (gen_04)",
    "Asked ": "يُطرَح ",
    "between phases 1 and 2 — before ABCDE ever runs":
        "بين المرحلتين 1 و2 — قبل أن يعمل ABCDE أصلاً",
    " — jumping straight to the Catastrophic Hemorrhage protocol. The chart encodes clinical precedence ":
        " — قافزاً مباشرةً إلى بروتوكول النزيف الكارثي. المخطط يُرمِّز الأولوية السريرية ",
    "positionally": "موضعياً",
    "Our engine encodes the same precedence as salience":
        "محركنا يُرمِّز الأولوية نفسها كأسبقية (salience)",
    " — coming up in Inference I.": " — قادمة في الاستدلال I.",
    "SARC chart #1 · p.1 · gen_04 → jump to hemorrhage (drawn on the chart)":
        "مخطط SARC #1 · ص.1 · gen_04 ← قفزة إلى النزيف (مرسومة على المخطط)",

    # ═══ s05 — sources ═══
    "KNOWLEDGE SOURCES": "مصادر المعرفة",
    "Expert-validated knowledge — never our invention": "معرفة مصدَّقة من خبير — لا اختراعنا أبداً",
    "SARC official SOP flowcharts": "مخططات SOP الرسمية لدى SARC",
    "The 12-chart first-responder deck; 5 in scope for v1:":
        "حزمة المُسعف الأول ذات 12 مخططاً؛ 5 منها في نطاق الإصدار الأول:",
    "#1 General Assessment": "#1 التقييم العام",
    "#3 CPR Adult": "#3 إنعاش البالغين CPR",
    "#7 Heimlich / Choking": "#7 هايملك / الاختناق",
    "#8 Upper Airway": "#8 المجرى الهوائي العلوي",
    "#10 Catastrophic Hemorrhage": "#10 النزيف الكارثي",
    "An expert in the loop": "خبير في الحلقة",
    "M.GH — paramedic on the team. ": "M.GH — مُسعف ضمن الفريق. ",
    "Collected the source charts, resolved ambiguities during extraction, and validated the "
    "transcribed knowledge. Knowledge acquisition with the expert at the table, not by email.":
        "جمع المخططات المصدرية، وحلّ الالتباسات أثناء الاستخراج، وصادق على المعرفة المنقولة. "
        "اكتسابٌ للمعرفة والخبيرُ إلى الطاولة، لا عبر البريد.",
    "Rule zero: transcribe the chart — never “improve” medical content.":
        "القاعدة صفر: انقل المخطط كما هو — ولا “تُحسِّن” المحتوى الطبي أبداً.",

    # ═══ s06 — rejected design ═══
    "DESIGN — WHAT WE REJECTED": "التصميم — ما رفضناه",
    "One @Rule per box is not a knowledge base": "قاعدة @Rule لكل صندوق ليست قاعدة معرفة",
    "× 59 rules": "× 59 قاعدة",
    "Knowledge ": "المعرفة ",
    "trapped inside code": "محبوسة داخل الكود",
    " — every medical revision is a code change.": " — كل مراجعة طبية تصبح تعديلاً برمجياً.",
    "The rule engine adds nothing: ": "محرك القواعد لا يضيف شيئاً: ",
    "no inference is demonstrated": "لا استدلال يُعرَض",
    "Experta reduced to a ": "يُختزَل Experta إلى ",
    "flowchart costume": "زيّ تنكّري لمخطط",
    "“Exactly like a web app with static hardcoded pages — and no database.”":
        "“تماماً كتطبيق ويب بصفحات ثابتة مكتوبة يدوياً — وبلا قاعدة بيانات.”",

    # ═══ s07 — built design A ═══
    "DESIGN — WHAT WE BUILT": "التصميم — ما بنيناه",
    "Knowledge is data; inference is generic": "المعرفة بيانات؛ والاستدلال عام",
    "KNOWLEDGE — data/*.json": "المعرفة — data/*.json",
    "one tree per chart · 59 nodes · full provenance": "شجرة لكل مخطط · 59 عقدة · سجل منشأ كامل",
    "loads any conforming tree": "يحمّل أي شجرة مطابقة",
    "INFERENCE — engine.py": "الاستدلال — engine.py",
    "one KnowledgeEngine": "محرك KnowledgeEngine واحد",
    "8 generic rules": "8 قواعد عامة",
    "zero chart-specific code": "صفر كود خاص بمخطط",
    "SCHEMA.md — the contract between them   ·   validate.py — fails loudly on any broken edge, "
    "orphan node, or bad leaf":
        "SCHEMA.md — العقد بينهما   ·   validate.py — يفشل بصوت عالٍ عند أي حافة مكسورة أو عقدة يتيمة أو ورقة خاطئة",
    "This separation is the textbook definition of a knowledge-based system.":
        "هذا الفصل هو التعريف المدرسي للنظام المبني على المعرفة.",

    # ═══ s08 — built design B ═══
    "…and the whole product stands on that separation": "…والمنتج كله يقف على هذا الفصل",
    "renders whatever node the engine serves": "يعرض أي عقدة يقدّمها المحرك",
    "contract driven by node type — not by rules": "عقد مدفوع بنوع العقدة — لا بالقواعد",
    "▲ sits on top of ▲": "▲ يقف فوق ▲",
    "KNOWLEDGE (JSON)": "المعرفة (JSON)",
    "5 charts · 59 nodes": "5 مخططات · 59 عقدة",
    "INFERENCE (Experta)": "الاستدلال (Experta)",
    "8 generic rules + 3 inference layers": "8 قواعد عامة + 3 طبقات استدلال",
    "generic rules": "قواعد عامة",
    "knowledge nodes": "عقدة معرفية",
    "protocols": "بروتوكولات",
    "Falsifiable claim: chart #6 = drop one JSON file in data/ — zero code change. Test us in Q&A.":
        "ادّعاء قابل للدحض: المخطط #6 = إسقاط ملف JSON واحد في data/ — صفر تعديل كود. اختبرونا في الأسئلة.",

    # ═══ s09 — pdf→json ═══
    "KNOWLEDGE ACQUISITION": "اكتساب المعرفة",
    "Faithfulness is engineered, not promised": "الأمانة تُهندَس ولا تُوعَد",
    "drawn on the chart · p.10": "مرسوم على المخطط · ص.10",
    "Visual-only extraction": "استخراج بصري فقط",
    " — pages rasterized @180 DPI and read as images. Text extraction drops the arrows, and ":
        " — تُحوَّل الصفحات إلى صور بدقة 180 DPI وتُقرأ كصور؛ استخراج النص يُسقط الأسهم، و",
    "the arrows ARE the logic": "الأسهم هي المنطق",
    "Every node cites its ": "كل عقدة تذكر ",
    "source page": "صفحتها المصدرية",
    "Provenance audit trail: ": "سجل تدقيق المنشأ (provenance): ",
    "58 of 59 nodes are source": "58 من 59 عقدة source",
    "; exactly 1 is added (navigation-only).": "؛ وواحدة فقط added (للتنقّل فقط).",
    "fails loudly": "يفشل بصوت عالٍ",
    ": broken edge, orphan node, bad leaf → non-zero exit.":
        ": حافة مكسورة، عقدة يتيمة، ورقة خاطئة ← خروج بغير صفر.",

    # ═══ s10 — engine in Experta terms ═══
    "THE ENGINE, IN EXPERTA TERMS": "المحرك بمصطلحات Experta",
    "Forward chaining = declare → match → fire": "الاستدلال الأمامي = declare ← match ← fire",
    "— the six Fact types = the whole working memory": "— أنواع الحقائق الستة = كامل الذاكرة العاملة",
    "One ": "فئة فرعية واحدة من ",
    " subclass; charts are ": "؛ والمخططات ",
    "facts about position": "حقائق عن الموضع",
    ", not rules.": "، لا قواعد.",
    "Each answer ": "كل إجابة ",
    "retracts / declares": "تسحب / تعلن",
    " a fact → the RETE network re-matches → the next rule fires. ":
        " حقيقةً ← فتعيد شبكة RETE المطابقة ← وتنطلق القاعدة التالية. ",
    "That chain is the inference.": "هذا التسلسل هو الاستدلال.",
    "8 rules total": "8 قواعد فقط",
    " walk all 59 nodes.": " تمشي كل الـ 59 عقدة.",
    "11 automated tests — every inference behavior is proven, not claimed":
        "11 اختباراً آلياً — كل سلوك استدلالي مُثبَت لا مُدّعى",

    # ═══ s11 — inference I ═══
    "INFERENCE I — SALIENCE & CONFLICT RESOLUTION": "الاستدلال I — الأسبقية وحسم التعارض",
    "Salience encodes clinical precedence": "الأسبقية ترمِّز الأولوية السريرية",
    "catastrophic bleeding — key b · bleed-out kills fastest":
        "نزيف كارثي — المفتاح b · النزف يقتل أسرع",
    "not breathing / no pulse — keys n · p": "لا يتنفس / لا نبض — المفتاحان n · p",
    "unconscious — key u": "فاقد الوعي — المفتاح u",
    "the baseline chart walker": "المُمشّي الأساسي للمخطط",
    "At ": "عند ",
    "every": "كل",
    " prompt, the paramedic can assert a ": " سؤال، يمكن للمُسعف أن يؤكد حقيقة ",
    " fact ": " ",
    "instead of answering": "بدل أن يجيب",
    "Two dangers at once? ": "خطران معاً؟ ",
    "Conflict resolution": "حسم التعارض",
    ": the highest salience fires first — proven in TEST 1, not hand-sequenced.":
        ": الأسبقية الأعلى تنطلق أولاً — مُثبَت في الاختبار 1، لا مُرتَّب يدوياً.",
    "Guards: each override ": "الحُرّاس: كل تجاوز يسحب (",
    "s its Danger (fires once) and never re-enters the protocol it's already in.":
        ") حقيقة الخطر — ينطلق مرة واحدة، ولا يعيد الدخول إلى بروتوكول هو فيه أصلاً.",
    "verbatim engine output · presentation/traces/override_bleeding_en.txt":
        "مخرجات المحرك حرفياً · presentation/traces/override_bleeding_en.txt",
    "A paper chart cannot accept an asynchronous fact.":
        "المخطط الورقي لا يستطيع قبول حقيقة غير متزامنة.",

    # ═══ s12 — inference II ═══
    "INFERENCE II — CERTAINTY FACTOR": "الاستدلال II — عامل اليقين",
    "Uncertainty is data too": "عدم اليقين بيانات أيضاً",
    "cpr_11 — “[1] Sign of life?”": "cpr_11 — “[1] علامة حياة؟”",
    "“Gasping is not considered efficient breathing” — chart #3, p.3":
        "“اللهث لا يُعدّ تنفساً فعّالاً” — المخطط #3، ص.3",
    "threshold 0.5": "العتبة 0.5",
    "none": "لا شيء",
    "unsure": "غير متأكد",
    "likely": "محتمل",
    "certain": "متأكد",
    "← below 0.5 → CPR branch (cpr_14) — “if in doubt, compress”":
        "← أدنى من 0.5 ← فرع CPR (cpr_14) — “في الشك، اضغط”",
    "≥ 0.5 → ventilation branch (cpr_12) →": "≥ 0.5 ← فرع التهوية (cpr_12) ←",
    "Experta has ": "لا يملك Experta ",
    "no native CF": "عامل يقين CF أصيلاً",
    " → we model it as data: a ": " ← فنمذجناه كبيانات: حقيقة ",
    " fact + ": " + ",
    "one thresholding rule": "قاعدة عتبة واحدة",
    " (salience 20).": " (أسبقية 20).",
    "The conservative bias lives ": "التحيّز المحافظ يعيش ",
    "in the scale": "في المقياس",
    ": genuine doubt scores 0.2, far below the cut. Endpoints match a plain yes/no — only the "
    "ambiguous middle re-routes.":
        ": الشك الحقيقي يُسجَّل 0.2، أدنى بكثير من العتبة. الأطراف تطابق نعم/لا البسيطة — والوسط الغامض وحده يُعاد توجيهه.",
    "verbatim engine output · presentation/traces/cf_unsure_en.txt":
        "مخرجات المحرك حرفياً · presentation/traces/cf_unsure_en.txt",

    # ═══ walkthrough (13–22) — tree, panel, titles ═══
    "Two facts. One generic rule.": "حقيقتان. قاعدة عامة واحدة.",
    "Answer = retract, declare. RETE re-matches.": "الإجابة = سحب ثم إعلان. RETE يعيد المطابقة.",
    "That was the Preliminary phase — SSS.": "تلك كانت المرحلة التمهيدية — SSS.",
    "The chart's most important question. You decide.": "أهم سؤال في المخطط. أنتم تقرّرون.",
    "A jump: the knowledge is five separate trees.": "قفزة: المعرفة خمس أشجار منفصلة.",
    "A NEW kind of fact: state, not position.": "نوع جديد من الحقائق: حالة، لا موضع.",
    "Escalation: the fact remembers.": "التصعيد: الحقيقة تتذكر.",
    "Tier 3 is terminal: the engine refuses to spin.": "المستوى 3 نهائي: المحرك يرفض الدوران.",
    "Controlled → leaf. Zero chart-specific code.": "تمت السيطرة ← ورقة. صفر كود خاص بالمخطط.",
    "The road not taken — the NO branch": "الطريق غير المسلوك — فرع “لا”",
    "GENERAL ASSESSMENT — CHART #1": "التقييم العام — المخطط #1",
    "CATASTROPHIC HEMORRHAGE — CHART #10": "النزيف الكارثي — المخطط #10",
    "Safety": "السلامة",
    "Scene": "المشهد",
    "Situation": "الموقف",
    "◇ Life-threatening bleeding?": "◇ نزيف يهدد الحياة؟",
    "⇢ Hemorrhage": "⇢ النزيف",
    "Direct pressure · compression dressing": "ضغط مباشر · ضمادة ضاغطة",
    "◇ Active bleeding?": "◇ هل النزيف نشط؟",
    "Second compression bandage": "ضمادة ضاغطة ثانية",
    "Tourniquet — one palm above wound": "العاصبة — راحة يد فوق الجرح",
    "Transport to health center": "نقل إلى مركز صحي",
    "URGENT transport": "نقل عاجل",
    "hem_03 · TIER 2": "hem_03 · المستوى 2",
    "hem_05 · terminal": "hem_05 · نهائي",
    "yes →  >> JUMP to chart 'hemorrhage' <<": "نعم ← >> قفزة إلى مخطط 'hemorrhage' <<",
    "yes — still bleeding": "نعم — النزيف مستمر",
    "✓ no — controlled": "✓ لا — تمت السيطرة",
    "✓ no": "✓ لا",
    "⚠ yes at terminal tier → HOLD, no tier 4 (flagged divergence)":
        "⚠ نعم عند المستوى النهائي ← تثبيت، لا مستوى 4 (تباين مُعلَّم)",
    "SARC charts #1 + #10 · data/general_assessment.json · data/hemorrhage.json":
        "مخطّطا SARC #1 + #10 · data/general_assessment.json · data/hemorrhage.json",
    "ENGINE STATE": "حالة المحرك",
    "WORKING MEMORY": "الذاكرة العاملة",
    "RULE FIRED": "القاعدة المُطلَقة",
    "Δ THIS STEP": "Δ هذه الخطوة",
    "ENGINE OUTPUT (VERBATIM)": "مخرجات المحرك (حرفياً)",
    "real session · presentation/traces/walkthrough_yes_branch_en.txt":
        "جلسة حقيقية · presentation/traces/walkthrough_yes_branch_en.txt",
    "real session · presentation/traces/walkthrough_no_branch_en.txt":
        "جلسة حقيقية · presentation/traces/walkthrough_no_branch_en.txt",
    "salience 0": "أسبقية 0",
    "salience 0 · fired twice": "أسبقية 0 · أُطلقت مرتين",
    "salience 0 · resolves the jump": "أسبقية 0 · تحلّ القفزة",
    "salience 50": "أسبقية 50",
    "salience 10": "أسبقية 10",
    "exit, then leaf": "خروج، ثم ورقة",
    "ABCDE never ran — circulation-first, as structure.":
        "ABCDE لم يعمل قط — الدورة الدموية أولاً، بنيوياً.",
    "The escalation tier now lives in working memory.":
        "مستوى التصعيد يعيش الآن في الذاكرة العاملة.",
    "It never re-asks tier 1 — the fact remembers.":
        "لا يعيد سؤال المستوى 1 أبداً — الحقيقة تتذكر.",
    "Chart draws an endless re-apply loop; we cap at terminal — a flagged divergence.":
        "المخطط يرسم حلقة إعادة لا نهائية؛ ونحن نتوقف عند النهائي — تباين مُعلَّم.",
    "YOUR ANSWER BECOMES A FACT": "إجابتك تصبح حقيقة",
    "YES": "نعم",
    "blood is spreading fast": "الدم ينتشر بسرعة",
    "NO": "لا",
    "no life-threatening bleed": "لا نزيف يهدد الحياة",
    # wno strip
    "Primary Assessment — AVPU + ABCDE": "التقييم الأولي — AVPU + ABCDE",
    "Stable or unstable?": "مستقر أم غير مستقر؟",
    "Unstable: immediate action, BLS": "غير مستقر: تصرف فوري، BLS",
    "Secondary Assessment — SAMPLER · OPQRST": "التقييم الثانوي — SAMPLER · OPQRST",
    "Continuous Assessment & Orientation": "التقييم المستمر والتوجيه",
    "No new fact types here — this is the plain walk at salience 0.":
        "لا أنواع حقائق جديدة هنا — هذا هو المشي العادي عند أسبقية 0.",
    "▶ …and the YES branch is where the inference lives — watch it":
        "▶ …وفرع “نعم” هو حيث يعيش الاستدلال — شاهدوه",

    # ═══ s24 — FastAPI ═══
    "INTEGRATION — THE API": "التكامل — واجهة API",
    "The API contract is a consequence of the architecture": "عقد API نتيجةٌ للمعمارية",
    "Response shapes are driven by ": "أشكال الاستجابة مدفوعة بـ",
    "node type from the JSON knowledge": "نوع العقدة من معرفة JSON",
    " — never by internal rules or salience.": " — لا بالقواعد الداخلية ولا الأسبقية أبداً.",
    "New rules → ": "قواعد جديدة ← ",
    "zero API change": "صفر تغيير في API",
    ". New chart → ": ". مخطط جديد ← ",
    "auto-discovered": "يُكتشَف تلقائياً",
    " by GET /charts.": " عبر GET /charts.",
    "Every text field ships ": "كل حقل نصي يصل ",
    "both languages": "باللغتين",
    " → switching EN↔AR needs no server round-trip.": " ← تبديل EN↔AR لا يحتاج أي دورة إلى الخادم.",

    # ═══ s25 — Flutter app ═══
    "INTEGRATION — THE APP": "التكامل — التطبيق",
    "The same knowledge, in a responder's pocket": "المعرفة نفسها في جيب المُسعف",
    "ResQRules · Heimlich Maneuver": "ResQRules · مناورة هايملك",
    "ResQRules · Catastrophic Hemorrhage": "ResQRules · النزيف الكارثي",
    "BLEEDING | NO BREATH | NO PULSE | UNCONSC.": "نزيف | لا تنفس | لا نبض | فاقد الوعي",
    "Suspect foreign body obstruction? (Universal sign: hands to throat…)":
        "هل يُشتبه في انسداد جسم غريب؟ (العلامة العالمية: اليدان على الحلق…)",
    "yes": "نعم",
    "no": "لا",
    "chk_01 · p.7": "chk_01 · ص.7",
    "⚡ OVERRIDE → Catastrophic Hemorrhage · salience 100": "⚡ تجاوز ← النزيف الكارثي · أسبقية 100",
    "Control of external bleeding: direct compression on the wound…":
        "السيطرة على النزيف الخارجي: ضغط مباشر على الجرح…",
    "continue": "متابعة",
    "hem_01 · p.10 · tier 1/3": "hem_01 · ص.10 · المستوى 1/3",
    "✓ Urgent and safe transport to a health center.": "✓ نقل عاجل وآمن إلى مركز صحي.",
    "↺ new session": "↺ جلسة جديدة",
    "question screen": "شاشة سؤال",
    "danger-panel override (Inference I, as UI)": "تجاوز من لوحة الخطر (الاستدلال I كواجهة)",
    "terminal action leaf": "ورقة إجراء نهائية",
    "One widget per server node ": "عنصر واجهة واحد لكل ",
    " — ": " من عقد الخادم — ",
    "the KBS drives the UI": "النظام المعرفي يقود الواجهة",
    "; the shell never changes.": "؛ والهيكل لا يتغير أبداً.",
    "The persistent ": "",
    "danger panel": "لوحة الخطر الدائمة",
    " = the salience overrides, as UI.": " = تجاوزات الأسبقية، كواجهة.",
    "Instant EN↔AR — both languages arrive in every response; RTL flips locally.":
        "تبديل فوري EN↔AR — تصل اللغتان في كل استجابة؛ وينقلب اتجاه RTL محلياً.",
    "Stack, in one breath: Clean Architecture · Cubit · Retrofit.":
        "التقنيات بنَفَسٍ واحد: Clean Architecture · Cubit · Retrofit.",

    # ═══ s26 — demo (red) ═══
    "Live demo": "العرض الحي",
    "The engine narrates its own inference — watch the salience fire.":
        "المحرك يروي استدلاله بنفسه — راقبوا الأسبقية وهي تنطلق.",
    "danger key b → sal-100 preempt": "مفتاح الخطر b ← مقاطعة بأسبقية 100",
    "“unsure” at Sign of life? → CF routes to compressions":
        "“غير متأكد” عند علامة حياة؟ ← يوجّه CF إلى الضغطات",
    "the app, in the field": "التطبيق في الميدان",
    "(presenter: switch to the video / live terminal now)":
        "(المقدّم: انتقل الآن إلى الفيديو / الطرفية الحية)",

    # ═══ s27 — recap ═══
    "THE JOURNEY": "الرحلة",
    "From paper to a reasoning system": "من الورق إلى نظام يستدل",
    "SARC PDFs": "ملفات SARC",
    "visual-only extraction": "استخراج بصري فقط",
    "JSON knowledge": "معرفة JSON",
    "59 nodes · provenance": "59 عقدة · سجل المنشأ",
    "8 rules · 3 layers": "8 قواعد · 3 طبقات",
    "type-driven contract": "عقد مدفوع بالنوع",
    "bilingual · danger panel": "ثنائي اللغة · لوحة الخطر",
    "Paper can't react.": "الورق لا يتفاعل.",
    "Knowledge as data + a small inference engine can.":
        "المعرفة كبيانات + محرك استدلال صغير يتفاعل.",
    "honest limits: jumps are one-way (no return-stack yet) · Phase-2 charts are JSON-only additions":
        "حدود صادقة: القفزات باتجاه واحد (لا مكدس عودة بعد) · مخططات المرحلة 2 إضافات JSON فقط",

    # ═══ s28 — team ═══
    "THE TEAM — IN JOURNEY ORDER": "الفريق — بترتيب الرحلة",
    "Knowledge → engine → API → app": "المعرفة ← المحرك ← API ← التطبيق",
    "KNOWLEDGE": "المعرفة",
    "ENGINE": "المحرك",
    "APP": "التطبيق",
    "APP · OPS": "التطبيق · العمليات",
    "Software engineer with paramedic experience · knowledge source & reference collector · Flutter dev":
        "مهندس برمجيات بخبرة إسعافية · مصدر المعرفة وجامع المراجع · مطوّر Flutter",
    "Python expert · AI engineer — the Experta inference engine":
        "خبير Python · مهندس ذكاء اصطناعي — محرك الاستدلال Experta",
    "Backend engineer — wrapped the engine in FastAPI":
        "مهندس خلفية — غلّف المحرك بواجهة FastAPI",
    "Flutter developer & designer": "مطوّر Flutter ومصمّم",
    "Flutter expert · UI designer · DevOps on the server · Linux lover":
        "خبير Flutter · مصمّم واجهات · DevOps على الخادم · عاشق Linux",
    "Supervised by Miss Omama": "بإشراف Miss Omama",

    # ═══ s29 — thanks (red) ═══
    "Thank you, Miss Omama.": "شكراً لكِ، Miss Omama.",
    "For the guidance that kept the knowledge honest and the inference real.":
        "على التوجيه الذي أبقى المعرفة أمينة والاستدلال حقيقياً.",
    "Questions?": "أسئلتكم؟",
    "ResQRules · 8 rules · 59 nodes · 5 protocols": "ResQRules · 8 قواعد · 59 عقدة · 5 بروتوكولات",
}

# walkthrough kickers are generated (STEP 1..10 OF 10)
for _i in range(1, 11):
    TR[f"FLOW WALKTHROUGH · STEP {_i} OF 10"] = f"التتبع الحي · الخطوة {_i} من 10"


# ── mechanics ─────────────────────────────────────────────────────────────────
def set_cs_font(run, name):
    """Set the complex-script typeface so Arabic renders in the right font."""
    rPr = run._r.get_or_add_rPr()
    cs = rPr.find(qn("a:cs"))
    if cs is None:
        cs = rPr.makeelement(qn("a:cs"), {})
        rPr.append(cs)
    cs.set("typeface", name)


def translate_run(run):
    """Returns True if translated, False if intentionally kept, None if unknown."""
    t = run.text
    if not t or not t.strip():
        return False
    if run.font.name == MONO:                    # verbatim evidence — never touch
        return False
    if not re.search(r"[A-Za-z]", t):            # digits / arrows / Arabic already
        return False
    core = t.strip()
    if core in KEEP:
        return False
    if re.fullmatch(r"(gen|hem|cpr|chk|air)_\d+", core):   # node ids stay verbatim
        return False
    if t in TR:
        run.text = TR[t]
    elif core in TR:                             # preserve original spacing
        lead = t[: len(t) - len(t.lstrip())]
        trail = t[len(t.rstrip()):]
        run.text = lead + TR[core] + trail
    else:
        return None
    set_cs_font(run, AR_FONT)
    return True


def main():
    prs = Presentation(str(SRC))
    missing, n_runs = [], 0
    for si, slide in enumerate(prs.slides, 1):
        for shape in slide.shapes:
            if not shape.has_text_frame:
                continue
            for para in shape.text_frame.paragraphs:
                dirty = False
                for run in para.runs:
                    res = translate_run(run)
                    if res is True:
                        dirty = True
                        n_runs += 1
                    elif res is None:
                        missing.append((si, run.text))
                if dirty:                        # correct Arabic bidi + punctuation
                    if para.alignment is None:   # pin pre-rtl default so layout matches EN deck
                        para.alignment = PP_ALIGN.LEFT
                    para._p.get_or_add_pPr().set("rtl", "1")
    prs.save(str(OUT))
    print(f"slides: {len(prs.slides._sldIdLst)} | translated runs: {n_runs}")
    print(f"saved {OUT}")
    if missing:
        print(f"\nUNTRANSLATED ({len(missing)}) — add to TR or KEEP:")
        for si, t in missing:
            print(f"  slide {si:2}: {t!r}")
        sys.exit(1)
    print("all display strings covered.")


if __name__ == "__main__":
    main()
