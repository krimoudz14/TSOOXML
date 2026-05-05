import { resolve } from "node:path";

import {
  type Block,
  cell,
  field,
  footnote,
  heading1,
  heading2,
  heading3,
  heading4,
  numberedItem,
  pageNumber,
  paragraph,
  row,
  table,
  tableOfAppendices,
  tableOfFigures,
  tableOfTables,
  text,
  toc,
  type DocxLayout,
  type DocxSection,
  type Inline,
  type Paragraph,
  writeDocx,
} from "../src/index.js";

const outputPath = process.env.TSOOXML_OUTPUT
  ? resolve(process.cwd(), process.env.TSOOXML_OUTPUT)
  : resolve(process.cwd(), "output", "arabic-thesis-demo.docx");

const a4Layout: DocxLayout = {
  pageSize: {
    width: 11906,
    height: 16838,
  },
  margins: {
    top: 1134,
    right: 1134,
    bottom: 1134,
    left: 1134,
    header: 720,
    footer: 720,
  },
};

function body(...runs: Array<Inline | string>): Paragraph {
  return {
    ...paragraph(...rtlize(runs)),
    rtl: true,
    alignment: "justify",
    lineSpacing: 360,
    spacingAfter: 120,
  };
}

function rightParagraph(...runs: Array<Inline | string>): Paragraph {
  return {
    ...paragraph(...rtlize(runs)),
    rtl: true,
    alignment: "right",
    lineSpacing: 360,
    spacingAfter: 120,
  };
}

function centeredParagraph(...runs: Array<Inline | string>): Paragraph {
  return {
    ...paragraph(...rtlize(runs)),
    rtl: true,
    alignment: "center",
    lineSpacing: 360,
    spacingAfter: 120,
  };
}

function rtlize(runs: readonly (Inline | string)[]): Inline[] {
  return runs.map((run) => {
    if (typeof run === "string") {
      return text(run, { rtl: true });
    }

    if (run.type === "field") {
      return run;
    }

    if (run.type === "footnote") {
      return {
        ...run,
        paragraphs: run.paragraphs.map((paragraphValue) => ({
          ...paragraphValue,
          rtl: true,
          alignment: paragraphValue.alignment ?? "right",
          runs: rtlize(paragraphValue.runs),
        })),
      };
    }

    return {
      ...run,
      rtl: run.rtl ?? true,
    };
  });
}

function arabicFootnote(value: string) {
  const note = rtlize([footnote(value)])[0];

  if (!note) {
    throw new Error("Failed to create Arabic footnote.");
  }

  return note;
}

function thesisHeading1(value: string): Paragraph {
  return {
    ...heading1(value),
    rtl: true,
    alignment: "right",
    spacingBefore: 160,
    spacingAfter: 140,
  };
}

function thesisHeading2(value: string): Paragraph {
  return {
    ...heading2(value),
    rtl: true,
    alignment: "right",
    spacingBefore: 140,
    spacingAfter: 100,
  };
}

function thesisHeading3(value: string): Paragraph {
  return {
    ...heading3(value),
    rtl: true,
    alignment: "right",
    spacingBefore: 120,
    spacingAfter: 80,
  };
}

function thesisHeading4(value: string): Paragraph {
  return {
    ...heading4(value),
    rtl: true,
    alignment: "right",
    spacingBefore: 100,
    spacingAfter: 60,
  };
}

function numberedLine(value: string, level = 0): Paragraph {
  return {
    ...numberedItem(...rtlize([value])),
    rtl: true,
    alignment: "right",
    spacingAfter: 80,
    list: { kind: "number", level },
  };
}

function headerFor(sectionName: string) {
  return {
    blocks: [
      {
        ...rightParagraph(text(sectionName, { bold: true, fontSize: 11, color: "1F4E78" })),
        spacingAfter: 0,
        lineSpacing: 240,
      },
    ],
  };
}

function footerFor() {
  return {
    blocks: [
      {
        ...centeredParagraph(
          text("الصفحة ", { bold: true, fontSize: 10 }),
          text(" ", { fontSize: 10 }),
          pageNumber("1"),
        ),
        spacingAfter: 0,
        lineSpacing: 240,
      },
    ],
  };
}

function section(
  name: string,
  blocks: readonly Block[],
  options?: {
    pageNumbering?: DocxSection["pageNumbering"];
    headerless?: boolean;
    footerless?: boolean;
  },
): DocxSection {
  return {
    blocks,
    layout: a4Layout,
    rtl: true,
    restartFootnotesEachPage: true,
    ...(options?.pageNumbering ? { pageNumbering: options.pageNumbering } : {}),
    ...(options?.headerless ? {} : { header: headerFor(name) }),
    ...(options?.footerless ? {} : { footer: footerFor() }),
  };
}

function rtlCell(value: string, bold = false) {
  return cell(
    {
      ...rightParagraph(text(value, { bold })),
      spacingAfter: 0,
      lineSpacing: 300,
    },
  );
}

function caption(label: string, title: string): Paragraph {
  return {
    ...rightParagraph(
      text(`${label} `, { bold: true }),
      field(` SEQ ${label} \\* ARABIC `, "1"),
      text(`: ${title}`),
    ),
    spacingBefore: 80,
    spacingAfter: 80,
  };
}

const coverPage: Block[] = [
  centeredParagraph(text("الجمهورية الجزائرية الديمقراطية الشعبية", { bold: true, fontSize: 16 })),
  centeredParagraph(text("وزارة التعليم العالي والبحث العلمي", { bold: true, fontSize: 15 })),
  centeredParagraph(text("جامعة افتراضية للنموذج التطبيقي", { bold: true, fontSize: 15 })),
  centeredParagraph(text("كلية العلوم الإنسانية والاجتماعية", { bold: true, fontSize: 14 })),
  centeredParagraph(text("قسم علوم الإعلام والاتصال", { bold: true, fontSize: 14 })),
  {
    ...centeredParagraph(""),
    spacingAfter: 420,
  },
  centeredParagraph(text("مذكرة تخرج لنيل شهادة الماستر", { bold: true, fontSize: 17, color: "1F4E78" })),
  centeredParagraph(text("تخصص: تكنولوجيا التعليم الرقمي", { bold: true, fontSize: 14 })),
  {
    ...centeredParagraph(
      text("دور التكنولوجيا الرقمية في تحسين جودة التعليم الجامعي", {
        bold: true,
        fontSize: 22,
        color: "163A5F",
      }),
    ),
    spacingBefore: 360,
    spacingAfter: 360,
  },
  centeredParagraph(text("إعداد الطالب: أحمد بن يوسف", { fontSize: 13 })),
  centeredParagraph(text("تحت إشراف الأستاذة الدكتورة: سلمى بن عيسى", { fontSize: 13 })),
  {
    ...centeredParagraph(""),
    spacingAfter: 480,
  },
  centeredParagraph(text("السنة الجامعية: 2025 / 2026", { bold: true, fontSize: 13 })),
];

const basmalaPage: Block[] = [
  {
    ...centeredParagraph(text("بِسْمِ اللهِ الرَّحْمَنِ الرَّحِيمِ", { bold: true, fontSize: 22 })),
    spacingBefore: 1600,
    spacingAfter: 240,
  },
  centeredParagraph(
    text("﴿ وَقُل رَّبِّ زِدْنِي عِلْمًا ﴾", {
      fontSize: 16,
      color: "1F4E78",
    }),
  ),
];

const dedicationPage: Block[] = [
  thesisHeading1("الإهداء"),
  body("إلى الوالدين الكريمين اللذين كان دعمهما العلمي والمعنوي أساسًا في مواصلة هذا المسار الجامعي."),
  body("إلى الأساتذة الذين غرسوا فينا قيمة البحث الجاد، وإلى كل زميل شاركني التجربة والمعرفة والخبرة."),
  body("إلى كل طالب جامعي يؤمن بأن التحول الرقمي ليس ترفًا تقنيًا، بل مدخلًا فعليًا لتحسين التعلم والبحث العلمي."),
];

const thanksPage: Block[] = [
  thesisHeading1("الشكر والتقدير"),
  body("الحمد لله أولًا وآخرًا على التوفيق والإعانة في إنجاز هذا العمل الأكاديمي."),
  body("أتقدم بجزيل الشكر إلى الأستاذة المشرفة على ما قدمته من توجيه علمي دقيق وملاحظات منهجية أسهمت في تحسين مضمون هذه المذكرة."),
  body("كما أتوجه بالشكر إلى أعضاء هيئة التدريس وإدارة القسم لما وفرته من بيئة تعليمية ساعدت على إنجاز هذا البحث في صورة منظمة ومتكاملة."),
  body("ولا يفوتني أن أثمن مساهمة الطلبة والأساتذة الذين قدموا آراء وتجارب ميدانية دعمت الجانب التطبيقي لهذا العمل."),
];

const introductionPage: Block[] = [
  thesisHeading1("المقدمة"),
  thesisHeading2("تمهيد"),
  body(
    "يشهد التعليم الجامعي في العقود الأخيرة تحولات متسارعة بفعل التطور الرقمي، حيث أصبحت المنصات التعليمية، والموارد المفتوحة، وأنظمة التحليل الأكاديمي عناصر مؤثرة في طريقة تقديم المعرفة وقياس أثرها.",
  ),
  body(
    "ومع انتقال الجامعة إلى بيئات هجينة تجمع بين الحضور المادي والتفاعل الرقمي، برزت الحاجة إلى دراسة الدور الحقيقي للتكنولوجيا الرقمية في رفع جودة الخدمات التعليمية والبحثية والإدارية.",
    arabicFootnote("يُقصد بالتكنولوجيا الرقمية في هذا السياق مجموع الأدوات والمنصات والأنظمة التي تدعم التعلم والإدارة والتقييم في البيئة الجامعية."),
  ),
  thesisHeading2("إشكالية الدراسة"),
  body("تتمثل إشكالية الدراسة في السؤال الرئيس الآتي: إلى أي مدى تسهم التكنولوجيا الرقمية في تحسين جودة التعليم الجامعي من حيث الفاعلية البيداغوجية، والمرونة التنظيمية، وجودة نواتج التعلم؟"),
  thesisHeading2("أسباب اختيار الموضوع"),
  body("يرتبط اختيار الموضوع بأهميته الراهنة في سياق التحول الرقمي الذي تعرفه مؤسسات التعليم العالي، وبالرغبة في تقديم تصور تطبيقي يساعد على توظيف الأدوات الرقمية بشكل أكثر فاعلية."),
  thesisHeading2("أهمية الموضوع"),
  body("تكمن أهمية الموضوع في كونه يعالج قضية جامعة بين البعد التقني والبعد التربوي والبعد الإداري، كما يساعد على بناء نموذج تفسيري لتأثير الرقمنة في جودة التعليم الجامعي."),
  thesisHeading2("أهداف الدراسة"),
  body("تهدف الدراسة إلى تحديد المفاهيم الأساسية، وبيان مجالات تأثير التكنولوجيا الرقمية، والكشف عن أهم التحديات التي تعيق التوظيف الأمثل، ثم اقتراح سبل عملية للتحسين."),
  thesisHeading2("المنهج المتبع"),
  body(
    "اعتمدت الدراسة على المنهج الوصفي التحليلي، مع الاستفادة من المعطيات المقارنة في قراءة بعض المؤشرات المرتبطة بالتفاعل والنجاح والمتابعة.",
    arabicFootnote("المنهج الوصفي التحليلي يُناسب الدراسات التي تجمع بين العرض المنظم للظاهرة وتفسير العلاقات بين عناصرها."),
  ),
  thesisHeading2("الصعوبات"),
  body("من أبرز الصعوبات تفاوت جاهزية البنية الرقمية بين المؤسسات، وتعدد المتغيرات التي تتداخل في قياس جودة التعليم، فضلًا عن اختلاف الممارسات التطبيقية بين التخصصات الجامعية."),
];

const planPage: Block[] = [
  thesisHeading1("خطة الدراسة"),
  body("انتظمت هذه المذكرة في مقدمة وخطة وثلاثة فصول وخاتمة وفهرس وملخص، وفق تسلسل يسمح بالانتقال من التأصيل النظري إلى التحليل التطبيقي ثم استشراف آفاق التطوير."),
  numberedLine("الفصل الأول: الإطار المفاهيمي والنظري للتكنولوجيا الرقمية وجودة التعليم الجامعي."),
  numberedLine("الفصل الثاني: مجالات تأثير التكنولوجيا الرقمية في تحسين جودة التعليم الجامعي."),
  numberedLine("الفصل الثالث: التحديات العملية وآفاق تطوير الاستخدام الرقمي في الجامعة."),
  numberedLine("الخاتمة: عرض أهم النتائج والتوصيات العملية."),
  numberedLine("الفهرس والملخص: لتيسير الرجوع إلى محتوى المذكرة وإبراز خلاصتها العامة."),
  body("كما روعي في توزيع المباحث والمطالب والفروع أن يكون البناء الداخلي متدرجًا ومنطقيًا، بما ييسر القراءة الأكاديمية والمناقشة العلمية."),
];

const chapterOne: Block[] = [
  thesisHeading1("الفصل الأول: الإطار المفاهيمي للتكنولوجيا الرقمية وجودة التعليم الجامعي"),
  body("يعرض هذا الفصل المفاهيم المؤسسة للموضوع ويحدد السياق النظري الذي يُفهم ضمنه التحول الرقمي في البيئة الجامعية."),
  thesisHeading2("المبحث الأول: المفاهيم الأساسية"),
  thesisHeading3("المطلب الأول: مفهوم التكنولوجيا الرقمية"),
  thesisHeading4("الفرع الأول: خصائص البيئة الرقمية"),
  body("تتميز البيئة الرقمية بالمرونة، وسرعة تداول المعرفة، وإمكانية التفاعل الآني وغير الآني، إضافة إلى القدرة على حفظ الأثر التعليمي وتحليله."),
  thesisHeading4("الفرع الثاني: أدوات التعلم الإلكتروني"),
  body("تشمل أدوات التعلم الإلكتروني المنصات التعليمية، والفصول الافتراضية، والبريد الجامعي، والمستودعات العلمية، وأنظمة إدارة التقييم."),
  thesisHeading3("المطلب الثاني: مفهوم جودة التعليم الجامعي"),
  thesisHeading4("الفرع الأول: البعد البيداغوجي"),
  body("يرتبط البعد البيداغوجي بجودة تصميم المقررات، ووضوح الأهداف، وتنوع طرائق الشرح والتقويم والمتابعة."),
  thesisHeading4("الفرع الثاني: البعد المؤسسي"),
  body("يتصل البعد المؤسسي بقدرة الجامعة على تنظيم الموارد والخدمات الأكاديمية والرقمية بما يضمن استمرارية الفعل التعليمي وكفاءته."),
  thesisHeading2("المبحث الثاني: الأسس النظرية"),
  thesisHeading3("المطلب الأول: التحول الرقمي كرافعة تنظيمية"),
  body("ينظر إلى التحول الرقمي بوصفه انتقالًا من استعمال الأدوات المنفصلة إلى بناء منظومة مترابطة تدعم التدريس والإدارة والخدمات الطالبية."),
  thesisHeading3("المطلب الثاني: الجودة بين القياس والتطوير"),
  body(
    "تقتضي الجودة بناء مؤشرات قابلة للقياس، مثل نسب التفاعل والالتزام ومعدلات النجاح ودرجة رضا الطلبة.",
    arabicFootnote("لا يُقصد بمؤشرات الجودة الحكم النهائي على المؤسسة، بل توفير بيانات تساعد على التحسين المستمر."),
  ),
  thesisHeading2("جدول توضيحي"),
  caption("جدول", "الأدوات الرقمية الجامعية وأثرها المتوقع على جودة التعليم"),
  table(
    [
      {
        header: true,
        cells: [rtlCell("الأداة الرقمية", true), rtlCell("الاستخدام الأكاديمي", true), rtlCell("الأثر المتوقع على الجودة", true)],
      },
      row(rtlCell("منصة إدارة التعلم"), rtlCell("تنظيم الدروس والواجبات"), rtlCell("تحسين المتابعة وتوحيد الوصول إلى الموارد")),
      row(rtlCell("الفصل الافتراضي"), rtlCell("المحاضرات المتزامنة"), rtlCell("رفع التفاعل وإتاحة الحضور عن بعد")),
      row(rtlCell("التحليلات التعليمية"), rtlCell("متابعة سلوك المتعلمين"), rtlCell("دعم القرار المبني على البيانات")),
    ],
    { widthPercent: 100, alignment: "right", rtl: true },
  ),
  caption("شكل", "نموذج تخطيطي لتدفق المعرفة في البيئة الجامعية الرقمية"),
  body("[يوضع هنا الشكل التوضيحي المرفق بالمذكرة عند توفر دعم الصور.]"),
];

const chapterTwo: Block[] = [
  thesisHeading1("الفصل الثاني: أثر التكنولوجيا الرقمية في تحسين جودة التعليم الجامعي"),
  body("يركز هذا الفصل على مجالات التأثير الفعلي للأدوات الرقمية في التدريس والتقويم والاتصال الأكاديمي."),
  thesisHeading2("المبحث الأول: أثرها في العملية التعليمية"),
  thesisHeading3("المطلب الأول: تحسين الوصول إلى المحتوى"),
  thesisHeading4("الفرع الأول: المرونة الزمنية"),
  body("تسمح المنصات الرقمية للطالب بالرجوع إلى المحتوى في أي وقت، وهو ما يقلل من أثر الغياب أو الفوارق الزمنية في التعلم."),
  thesisHeading4("الفرع الثاني: تنوع الموارد"),
  body("تجمع البيئة الرقمية بين النص والصوت والصورة والعرض التفاعلي، مما يعزز استيعاب الطلبة لمضامين المقرر."),
  thesisHeading3("المطلب الثاني: دعم التفاعل والمتابعة"),
  thesisHeading4("الفرع الأول: التواصل الأكاديمي"),
  body("يساعد التواصل الرقمي في تسريع الردود وتيسير الإعلان عن المواعيد والتعديلات وتقديم المرافقة الفردية للطلبة."),
  thesisHeading4("الفرع الثاني: التقويم المستمر"),
  body(
    "تُيسر الاختبارات الإلكترونية واستبيانات المتابعة عمليات القياس المستمر، كما تختصر وقت التصحيح وتزيد من دقة التتبع.",
    arabicFootnote("التقويم الرقمي لا يلغي الدور التربوي للأستاذ، بل يعيد توزيع الجهد من التصحيح اليدوي إلى التحليل والتوجيه."),
  ),
  thesisHeading2("المبحث الثاني: مؤشرات مقارنة"),
  body("يبين الجدول الآتي مثالًا مبسطًا لكيفية قراءة أثر التحول الرقمي على بعض المؤشرات الأكاديمية داخل مؤسسة جامعية افتراضية."),
  caption("جدول", "مقارنة بين المؤشرات الأكاديمية قبل التوظيف الرقمي وبعده"),
  table(
    [
      {
        header: true,
        cells: [rtlCell("المؤشر", true), rtlCell("قبل التوظيف الرقمي", true), rtlCell("بعد التوظيف الرقمي", true)],
      },
      row(rtlCell("متوسط الحضور"), rtlCell("68%"), rtlCell("84%")),
      row(rtlCell("تسليم الأعمال في الآجال"), rtlCell("54%"), rtlCell("81%")),
      row(rtlCell("الاستجابة للاستفسارات"), rtlCell("بطيئة ومتفاوتة"), rtlCell("أسرع وأكثر انتظامًا")),
      row(rtlCell("إتاحة الموارد"), rtlCell("مرتبطة بالحضور الورقي"), rtlCell("متاحة باستمرار عبر المنصة")),
    ],
    { widthPercent: 100, alignment: "right", rtl: true },
  ),
  thesisHeading3("المطلب الثالث: حدود التأثير"),
  body("على الرغم من النتائج الإيجابية، فإن أثر الرقمنة يظل مرتبطًا بجاهزية المستخدمين، ووضوح السياسات، وجودة البنية التقنية المعتمدة."),
];

const chapterThree: Block[] = [
  thesisHeading1("الفصل الثالث: التحديات وآفاق التطوير"),
  body("يُعالج هذا الفصل التحديات التي تحد من فاعلية التوظيف الرقمي، ثم يقترح مسارات تطوير قابلة للتطبيق."),
  thesisHeading2("المبحث الأول: التحديات العملية"),
  thesisHeading3("المطلب الأول: التحديات التقنية"),
  thesisHeading4("الفرع الأول: البنية التحتية"),
  body("تشكل محدودية الربط بالإنترنت وضعف تجهيز بعض القاعات والمخابر عائقًا مباشرًا أمام تعميم الممارسات الرقمية."),
  thesisHeading4("الفرع الثاني: أمن البيانات"),
  body("يفرض الاعتماد على الأنظمة الرقمية ضرورة وضع سياسات واضحة لحماية المعطيات الشخصية والملفات الأكاديمية."),
  thesisHeading3("المطلب الثاني: التحديات البشرية والتنظيمية"),
  thesisHeading4("الفرع الأول: التكوين"),
  body("يتطلب الانتقال الرقمي الناجح تدريبًا مستمرًا للأساتذة والطلبة والإداريين على المهارات والأدوات والسيناريوهات المناسبة."),
  thesisHeading4("الفرع الثاني: القيادة المؤسسية"),
  body("لا يمكن أن يتحقق التحول الرقمي بمجرد اقتناء الأدوات؛ بل يحتاج إلى رؤية مؤسسية، ومتابعة، وتقييم دوري لنتائج التنفيذ."),
  thesisHeading2("المبحث الثاني: آفاق التطوير"),
  thesisHeading3("المطلب الأول: مقترحات تنفيذية"),
  caption("جدول", "التحديات الرقمية في الجامعة والإجراءات المقترحة لمعالجتها"),
  table(
    [
      {
        header: true,
        cells: [rtlCell("التحدي", true), rtlCell("المظهر العملي", true), rtlCell("الإجراء المقترح", true)],
      },
      row(rtlCell("ضعف التكوين"), rtlCell("استعمال محدود للمنصات"), rtlCell("برنامج تكوين دوري متعدد المستويات")),
      row(rtlCell("تشتت الأنظمة"), rtlCell("تكرار البيانات وصعوبة المتابعة"), rtlCell("توحيد المنصات وربطها إداريًا")),
      row(rtlCell("مقاومة التغيير"), rtlCell("تباطؤ في التبني المؤسسي"), rtlCell("تحفيز الاستخدام وإبراز المكاسب العملية")),
    ],
    { widthPercent: 100, alignment: "right", rtl: true },
  ),
  thesisHeading3("المطلب الثاني: الرؤية المستقبلية"),
  body("تتمثل الرؤية المستقبلية في الانتقال من الرقمنة الإجرائية إلى الرقمنة الذكية القائمة على التحليلات والتخصيص ودعم القرار التربوي."),
  body("وعليه، فإن الجامعة الرقمية الناجحة هي التي تحقق توازنًا بين التكنولوجيا والبعد الإنساني وتبني نظامًا للتحسين المستمر."),
];

const conclusionPage: Block[] = [
  thesisHeading1("الخاتمة"),
  body("خلصت الدراسة إلى أن التكنولوجيا الرقمية تمثل رافعة حقيقية لتحسين جودة التعليم الجامعي إذا ما أدرجت ضمن تصور مؤسسي واضح يراعي الجوانب البيداغوجية والتنظيمية والتقنية."),
  body("وأظهرت القراءة التحليلية أن تحسين الوصول إلى المحتوى، ورفع التفاعل، وتسريع التقويم، وتعزيز التتبع تمثل أبرز مجالات الأثر الإيجابي."),
  body("كما تبين أن التحديات التقنية والبشرية والتنظيمية تظل عاملًا حاسمًا في تحديد مستوى الاستفادة، مما يفرض اعتماد التكوين المستمر وتطوير البنية التحتية وتوحيد المنصات."),
  body("وعليه توصي هذه المذكرة بربط التحول الرقمي بمؤشرات جودة واضحة، وباعتماد مقاربة تدريجية في التنفيذ تجمع بين التكوين والتجريب والتقييم الدوري."),
];

const tocPage: Block[] = [
  rightParagraph("يُظهر الفهرس الآتي مستويات العناوين الرئيسة والفرعية المعتمدة في هذه المذكرة."),
  toc({
    title: "الفهرس",
    levels: "1-4",
    rtl: true,
    alignment: "right",
    placeholderText: "سيظهر هذا الفهرس تلقائيًا عند فتح الملف وتحديث الحقول في Microsoft Word.",
  }),
];

const listOfTablesPage: Block[] = [
  rightParagraph("تجمع هذه القائمة عناوين الجداول المدرجة في المذكرة وفق ترتيب ورودها."),
  tableOfTables({
    title: "قائمة الجداول",
    captionLabel: "جدول",
    rtl: true,
    alignment: "right",
    placeholderText: "ستظهر قائمة الجداول تلقائيًا عند فتح الملف وتحديث الحقول في Microsoft Word.",
  }),
];

const listOfFiguresPage: Block[] = [
  rightParagraph("تجمع هذه القائمة عناوين الأشكال المدرجة في المذكرة وفق ترتيب ورودها."),
  tableOfFigures({
    title: "قائمة الأشكال",
    captionLabel: "شكل",
    rtl: true,
    alignment: "right",
    placeholderText: "ستظهر قائمة الأشكال تلقائيًا عند فتح الملف وتحديث الحقول في Microsoft Word.",
  }),
];

const listOfAppendicesPage: Block[] = [
  rightParagraph("تجمع هذه القائمة عناوين الملاحق المرفقة بالمذكرة وفق ترتيب ورودها."),
  tableOfAppendices({
    title: "قائمة الملاحق",
    captionLabel: "ملحق",
    rtl: true,
    alignment: "right",
    placeholderText: "ستظهر قائمة الملاحق تلقائيًا عند فتح الملف وتحديث الحقول في Microsoft Word.",
  }),
];

const appendicesPage: Block[] = [
  thesisHeading1("الملاحق"),
  caption("ملحق", "نموذج استبيان رضا الطلبة عن المنصات الجامعية الرقمية"),
  body("يقيس هذا الاستبيان مدى رضا الطلبة عن المنصات الجامعية الرقمية المستخدمة في التدريس والمتابعة والتقويم."),
  caption("ملحق", "دليل المقابلة المنظمة مع المسؤولين البيداغوجيين"),
  body("يستهدف الدليل جمع آراء المسؤولين البيداغوجيين حول واقع التحول الرقمي في الجامعة وأبرز التحديات التنظيمية."),
];

const abstractPage: Block[] = [
  thesisHeading1("الملخص"),
  body("تهدف هذه المذكرة إلى دراسة دور التكنولوجيا الرقمية في تحسين جودة التعليم الجامعي من خلال تحليل علاقتها بفاعلية التدريس، وجودة التقويم، ومستوى التفاعل، ومرونة الخدمات الجامعية."),
  body("اعتمدت الدراسة على المنهج الوصفي التحليلي، وانتهت إلى أن الأثر الإيجابي للتكنولوجيا الرقمية يتجلى بوضوح عندما تتوافر بيئة تنظيمية داعمة، وتكوين بشري مناسب، وبنية تقنية مستقرة."),
  body("وتوصي المذكرة بتبني رؤية مؤسسية شاملة للتحول الرقمي، وربط السياسات التعليمية بالمؤشرات القابلة للقياس، وتعزيز ثقافة الجودة المبنية على البيانات."),
  rightParagraph(
    text("الكلمات المفتاحية: ", { bold: true }),
    "التكنولوجيا الرقمية، جودة التعليم الجامعي، التحول الرقمي، المنصات التعليمية، الحوكمة الأكاديمية.",
  ),
];

const sections: DocxSection[] = [
  {
    blocks: coverPage,
    layout: a4Layout,
    rtl: true,
  },
  section("صفحة البسملة", basmalaPage, {
    pageNumbering: { format: "arabicAbjad", start: 1 },
  }),
  section("الإهداء", dedicationPage, {
    pageNumbering: { format: "arabicAbjad" },
  }),
  section("الشكر والتقدير", thanksPage, {
    pageNumbering: { format: "arabicAbjad" },
  }),
  section("المقدمة", introductionPage, {
    pageNumbering: { format: "arabicAbjad" },
  }),
  section("الخطة", planPage, {
    pageNumbering: { format: "arabicAbjad" },
  }),
  section("الفصل الأول", chapterOne, {
    pageNumbering: { format: "decimal", start: 1 },
  }),
  section("الفصل الثاني", chapterTwo, {
    pageNumbering: { format: "decimal" },
  }),
  section("الفصل الثالث", chapterThree, {
    pageNumbering: { format: "decimal" },
  }),
  section("الخاتمة", conclusionPage, {
    pageNumbering: { format: "decimal" },
  }),
  section("الفهرس", tocPage, {
    pageNumbering: { format: "decimal" },
  }),
  section("قائمة الجداول", listOfTablesPage, {
    pageNumbering: { format: "decimal" },
  }),
  section("قائمة الأشكال", listOfFiguresPage, {
    pageNumbering: { format: "decimal" },
  }),
  section("قائمة الملاحق", listOfAppendicesPage, {
    pageNumbering: { format: "decimal" },
  }),
  section("الملاحق", appendicesPage, {
    pageNumbering: { format: "decimal" },
  }),
  section("الملخص", abstractPage, {
    pageNumbering: { format: "decimal" },
  }),
];

await writeDocx(
  {
    title: "مذكرة تخرج تجريبية باللغة العربية",
    creator: "Codex",
    subject: "نموذج Word أكاديمي عربي",
    description: "ملف Word تجريبي منسق كمذكرة تخرج أكاديمية كاملة العناصر باللغة العربية.",
    sections,
    updateFieldsOnOpen: true,
  },
  outputPath,
);

console.log(`Wrote ${outputPath}`);
