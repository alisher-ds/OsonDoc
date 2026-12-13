import JSZip from 'jszip';

export interface SampleDocDescriptor {
  id: string;
  fileName: string;
  title: string;
  category: string;
  description: string;
  pagesHint: string;
}

export const SAMPLE_DOCUMENTS: SampleDocDescriptor[] = [
  {
    id: 'sample-contract',
    fileName: 'Mehnat_shartnomasi_namunasi.docx',
    title: 'Mehnat shartnomasi namunasi',
    category: 'Rasmiy hujjat',
    description:
      "Ish beruvchi va xodim o'rtasidagi asosiy majburiyatlar, ish haqi jadvali va shartlar bayoni.",
    pagesHint: '2 sahifa',
  },
  {
    id: 'sample-coursework',
    fileName: 'Kurs_ishi_Raqamli_iqtisodiyot.docx',
    title: 'Raqamli iqtisodiyot va kichik biznes',
    category: "O'quv ishi",
    description:
      "Sarlavhalar, tahliliy ko'rsatkichlar jadvali va xulosa qismini o'z ichiga olgan kurs ishi namunasi.",
    pagesHint: '2 sahifa',
  },
  {
    id: 'sample-proposal',
    fileName: 'Tijorat_taklifi_2026.docx',
    title: 'Veb-tizim yaratish bo‘yicha tijorat taklifi',
    category: 'Biznes',
    description:
      "Loyiha bosqichlari, muddatlar hamda narxlar jadvali keltirilgan tayyor tijorat taklifi.",
    pagesHint: '2 sahifa',
  },
];

type DocBlock =
  | { type: 'h1'; text: string }
  | { type: 'h2'; text: string }
  | { type: 'p'; text: string; boldPrefix?: string; italic?: boolean; align?: 'center' | 'right' | 'left' }
  | { type: 'bullet'; text: string }
  | { type: 'table'; headers: string[]; rows: string[][] };

function escapeXml(str: string): string {
  return str
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function buildParagraphXml(block: Exclude<DocBlock, { type: 'table' }>): string {
  if (block.type === 'h1') {
    return `
      <w:p>
        <w:pPr>
          <w:pStyle w:val="Heading1"/>
          <w:spacing w:before="120" w:after="160"/>
        </w:pPr>
        <w:r>
          <w:rPr>
            <w:b/>
            <w:color w:val="0F172A"/>
            <w:sz w:val="36"/>
          </w:rPr>
          <w:t>${escapeXml(block.text)}</w:t>
        </w:r>
      </w:p>`;
  }

  if (block.type === 'h2') {
    return `
      <w:p>
        <w:pPr>
          <w:pStyle w:val="Heading2"/>
          <w:spacing w:before="240" w:after="100"/>
        </w:pPr>
        <w:r>
          <w:rPr>
            <w:b/>
            <w:color w:val="1D4ED8"/>
            <w:sz w:val="26"/>
          </w:rPr>
          <w:t>${escapeXml(block.text)}</w:t>
        </w:r>
      </w:p>`;
  }

  if (block.type === 'bullet') {
    return `
      <w:p>
        <w:pPr>
          <w:ind w:left="420" w:hanging="220"/>
          <w:spacing w:after="90" w:line="300" w:lineRule="auto"/>
        </w:pPr>
        <w:r>
          <w:rPr><w:b/><w:sz w:val="22"/></w:rPr>
          <w:t xml:space="preserve">•  </w:t>
        </w:r>
        <w:r>
          <w:rPr><w:sz w:val="22"/><w:color w:val="1E293B"/></w:rPr>
          <w:t>${escapeXml(block.text)}</w:t>
        </w:r>
      </w:p>`;
  }

  const alignXml =
    block.align === 'center'
      ? '<w:jc w:val="center"/>'
      : block.align === 'right'
        ? '<w:jc w:val="right"/>'
        : '';

  const prefixRun = block.boldPrefix
    ? `<w:r><w:rPr><w:b/><w:sz w:val="22"/><w:color w:val="0F172A"/></w:rPr><w:t xml:space="preserve">${escapeXml(block.boldPrefix)}</w:t></w:r>`
    : '';

  const italicXml = block.italic ? '<w:i/>' : '';

  return `
    <w:p>
      <w:pPr>
        ${alignXml}
        <w:spacing w:after="140" w:line="310" w:lineRule="auto"/>
      </w:pPr>
      ${prefixRun}
      <w:r>
        <w:rPr>
          ${italicXml}
          <w:sz w:val="22"/>
          <w:color w:val="1E293B"/>
        </w:rPr>
        <w:t xml:space="preserve">${escapeXml(block.text)}</w:t>
      </w:r>
    </w:p>`;
}

function buildTableXml(headers: string[], rows: string[][]): string {
  const headerCells = headers
    .map(
      (h) => `
      <w:tc>
        <w:tcPr>
          <w:shd w:val="clear" w:color="auto" w:fill="F1F5F9"/>
          <w:tcMar>
            <w:top w:w="100" w:type="dxa"/>
            <w:bottom w:w="100" w:type="dxa"/>
            <w:left w:w="140" w:type="dxa"/>
            <w:right w:w="140" w:type="dxa"/>
          </w:tcMar>
        </w:tcPr>
        <w:p>
          <w:pPr><w:spacing w:after="0"/></w:pPr>
          <w:r>
            <w:rPr><w:b/><w:sz w:val="20"/><w:color w:val="0F172A"/></w:rPr>
            <w:t>${escapeXml(h)}</w:t>
          </w:r>
        </w:p>
      </w:tc>`
    )
    .join('');

  const bodyRows = rows
    .map((row) => {
      const cells = row
        .map(
          (cell) => `
          <w:tc>
            <w:tcPr>
              <w:tcMar>
                <w:top w:w="90" w:type="dxa"/>
                <w:bottom w:w="90" w:type="dxa"/>
                <w:left w:w="140" w:type="dxa"/>
                <w:right w:w="140" w:type="dxa"/>
              </w:tcMar>
            </w:tcPr>
            <w:p>
              <w:pPr><w:spacing w:after="0"/></w:pPr>
              <w:r>
                <w:rPr><w:sz w:val="20"/><w:color w:val="334155"/></w:rPr>
                <w:t>${escapeXml(cell)}</w:t>
              </w:r>
            </w:p>
          </w:tc>`
        )
        .join('');
      return `<w:tr>${cells}</w:tr>`;
    })
    .join('');

  return `
    <w:tbl>
      <w:tblPr>
        <w:tblW w:w="5000" w:type="pct"/>
        <w:tblBorders>
          <w:top w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/>
          <w:left w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/>
          <w:bottom w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/>
          <w:right w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/>
          <w:insideH w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>
          <w:insideV w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>
        </w:tblBorders>
      </w:tblPr>
      <w:tr>${headerCells}</w:tr>
      ${bodyRows}
    </w:tbl>
    <w:p><w:pPr><w:spacing w:after="120"/></w:pPr></w:p>`;
}

const SAMPLE_CONTENT: Record<string, DocBlock[]> = {
  'sample-contract': [
    { type: 'h1', text: 'MEHNAT SHARTNOMASI № 14/2026' },
    {
      type: 'p',
      text: 'Toshkent shahri — 2026-yil 15-mart',
      italic: true,
    },
    {
      type: 'p',
      text: 'Keyingi o‘rinlarda “Ish beruvchi” deb ataluvchi “Yangi Texnologiya” MChJ nomidan nizom asosida faoliyat yurituvchi direktor A. Karimov bir tomondan va keyingi o‘rinlarda “Xodim” deb ataluvchi fuqaro S. Rustamov ikkinchi tomondan O‘zbekiston Respublikasi Mehnat kodeksiga muvofiq ushbu shartnomani tuzdilar.',
    },
    { type: 'h2', text: '1. Shartnoma predmeti va ish joyi' },
    {
      type: 'p',
      boldPrefix: '1.1. Lavozim: ',
      text: 'Xodim Ish beruvchining dasturiy mahsulotlar bo‘limiga katta muhandis lavozimiga qabul qilinadi.',
    },
    {
      type: 'p',
      boldPrefix: '1.2. Sinov muddati: ',
      text: 'Xodimning kasbiy malakasini tekshirish maqsadida 3 (uch) oylik sinov muddati belgilanadi.',
    },
    {
      type: 'p',
      boldPrefix: '1.3. Ish tartibi: ',
      text: 'Haftasiga 5 kunlik, kuniga 8 soatlik ish jadvali (soat 09:00 dan 18:00 gacha, tushlik tanaffusi 13:00–14:00).',
    },
    { type: 'h2', text: '2. Mehnatga haq to‘lash tartibi' },
    {
      type: 'p',
      text: 'Xodimning oylik ish haqi lavozim maoshi hamda choraklik samaradorlik ustamalaridan iborat bo‘lib, har oyning 5- va 20-sanalarida plastik kartaga o‘tkaziladi:',
    },
    {
      type: 'table',
      headers: ['To‘lov turi', 'Hisoblash asosi', 'Miqdori (so‘m)'],
      rows: [
        ['Asosiy lavozim maoshi', 'Oylik shtat jadvali', '12 500 000'],
        ['Malaka ustamasi', 'Sertifikat asosida', '1 500 000'],
        ['Choraklik mukofot', 'KPI bajarilishi (100%)', '3 000 000 gacha'],
      ],
    },
    { type: 'h2', text: '3. Tomonlarning asosiy majburiyatlari' },
    {
      type: 'bullet',
      text: 'Ish beruvchi xavfsiz mehnat sharoitlari, zamonaviy kompyuter texnikasi va o‘z vaqtida ish haqi to‘lanishini kafolatlaydi.',
    },
    {
      type: 'bullet',
      text: 'Xodim lavozim yo‘riqnomasida belgilangan vazifalarni sifatli bajarishi, ichki tartib qoidalariga hamda tijorat siri talablariga rioya etishi shart.',
    },
    {
      type: 'bullet',
      text: 'Xodimga har yili davomiyligi 24 ish kunidan kam bo‘lmagan haq to‘lanadigan mehnat ta’tili beriladi.',
    },
    { type: 'h2', text: '4. Yakuniy qoidalar va imzolar' },
    {
      type: 'p',
      text: 'Ushbu shartnoma ikki nusxada tuzilgan bo‘lib, ikkala nusxa ham bir xil yuridik kuchga ega. Nizolar avvalo muzokaralar yo‘li bilan, kelishuvga erishilmaganda amaldagi qonunchilik tartibida hal etiladi.',
    },
    {
      type: 'table',
      headers: ['Ish beruvchi', 'Xodim'],
      rows: [
        ['“Yangi Texnologiya” MChJ', 'S. Rustamov'],
        ['Manzil: Toshkent sh., Amir Temur ko‘chasi, 45', 'Pasport: AD 4521890'],
        ['Imzo: __________________', 'Imzo: __________________'],
      ],
    },
  ],

  'sample-coursework': [
    { type: 'h1', text: 'Raqamli iqtisodiyot sharoitida kichik biznesni rivojlantirish' },
    {
      type: 'p',
      text: 'Toshkent Davlat Iqtisodiyot Universiteti — Kurs ishi namunasi',
      italic: true,
    },
    { type: 'h2', text: 'Kirish' },
    {
      type: 'p',
      text: 'So‘nggi yillarda raqamli texnologiyalarning jadal rivojlanishi kichik va o‘rta biznes subyektlari faoliyatini tubdan o‘zgartirmoqda. Onlayn to‘lov tizimlari, bulutli buxgalteriya hamda elektron hujjat aylanishi tadbirkorlarning operatsion xarajatlarini sezilarli darajada kamaytirish imkonini bermoqda.',
    },
    {
      type: 'p',
      text: 'Ushbu tadqiqotning asosiy maqsadi O‘zbekistonda kichik korxonalarning raqamli transformatsiya jarayonlarini o‘rganish va samaradorlikni oshirish bo‘yicha amaliy tavsiyalar ishlab chiqishdan iborat.',
    },
    { type: 'h2', text: '1. Kichik biznesda raqamli vositalar ulushi' },
    {
      type: 'p',
      text: 'O‘tkazilgan so‘rovnomalar natijasiga ko‘ra, xizmat ko‘rsatish va savdo sohasidagi tadbirkorlar eng ko‘p elektron hisob-fakturalar, CRM tizimlari hamda mobil ilovalar orqali buyurtma qabul qilish imkoniyatlaridan foydalanmoqdalar.',
    },
    {
      type: 'table',
      headers: ['Raqamli yo‘nalish', '2024-yil ulushi', '2026-yil ulushi', 'O‘sish'],
      rows: [
        ['Elektron hujjat aylanishi', '64%', '89%', '+25%'],
        ['Onlayn to‘lov integratsiyasi', '58%', '84%', '+26%'],
        ['Bulutli ombor va hisob', '31%', '57%', '+26%'],
        ['Avtomatlashtirilgan CRM', '22%', '46%', '+24%'],
      ],
    },
    { type: 'h2', text: '2. Asosiy muammolar va yechimlar' },
    {
      type: 'bullet',
      text: 'Kadrlar malakasi: hududlardagi kichik korxonalarda raqamli vositalar bilan ishlovchi mutaxassislar yetishmovchiligini qisqa muddatli amaliy kurslar orqali bartaraf etish.',
    },
    {
      type: 'bullet',
      text: 'Dasturiy ta’minot narxi: obuna asosidagi (SaaS) arzon va reklamasiz milliy dasturlarni keng joriy etish.',
    },
    {
      type: 'bullet',
      text: 'Axborot xavfsizligi: mijozlar ma’lumotlarini shifrlash va zaxira nusxalarni muntazam saqlash madaniyatini shakllantirish.',
    },
    { type: 'h2', text: 'Xulosa' },
    {
      type: 'p',
      text: 'Xulosa qilib aytganda, raqamli yechimlarni bosqichma-bosqich joriy etgan kichik korxonalarda mijozlarga xizmat ko‘rsatish tezligi o‘rtacha 1,8 barobarga oshgan, qog‘oz hujjatlar bilan bog‘liq xarajatlar esa 40 foizgacha qisqargan.',
    },
  ],

  'sample-proposal': [
    { type: 'h1', text: 'Tijorat taklifi: Korporativ portal va hujjatlar tizimi' },
    {
      type: 'p',
      text: 'Tayyorlandi: 2026-yil aprel · Amal qilish muddati: 30 kalendar kuni',
      italic: true,
    },
    { type: 'h2', text: '1. Loyiha haqida qisqacha' },
    {
      type: 'p',
      text: 'Biz sizning kompaniyangiz uchun ichki hujjatlarni tezkor ko‘rish, saralash va tasdiqlashga mo‘ljallangan zamonaviy veb-tizimni ishlab chiqishni taklif etamiz. Tizim telefon va kompyuterlarda birdek qulay ishlaydi hamda ortiqcha yuklamalarsiz tezkor ochiladi.',
    },
    { type: 'h2', text: '2. Bajariladigan ishlar va muddatlar' },
    {
      type: 'table',
      headers: ['Bosqich', 'Tavsif', 'Muddat', 'Qiymati (so‘m)'],
      rows: [
        ['1. Tahlil va dizayn', 'Foydalanuvchi oqimi va interfeys maketlari', '10 ish kuni', '14 000 000'],
        ['2. Frontend va mobil moslashuv', 'Tezkor interfeys va hujjat ko‘rish moduli', '18 ish kuni', '24 000 000'],
        ['3. Backend va xavfsizlik', 'Foydalanuvchi rollari va zaxiralash', '15 ish kuni', '22 000 000'],
        ['4. Sinov va ishga tushirish', 'Yuklama testi va xodimlarni o‘qitish', '7 ish kuni', '8 000 000'],
      ],
    },
    { type: 'h2', text: '3. Kafolat va texnik qo‘llab-quvvatlash' },
    {
      type: 'bullet',
      text: 'Tizim ishga tushirilgandan so‘ng 6 oy davomida bepul kafolatli texnik xizmat ko‘rsatiladi.',
    },
    {
      type: 'bullet',
      text: 'Barcha manba kodlari va hujjatlar loyiha yakunida to‘liq buyurtmachi ixtiyoriga topshiriladi.',
    },
    {
      type: 'bullet',
      text: 'To‘lov 3 bosqichda: 30% avans, 40% asosiy funksiyalar tayyor bo‘lganda, 30% yakuniy qabulda amalga oshiriladi.',
    },
  ],
};

const CONTENT_TYPES_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>`;

const RELS_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;

const WORD_RELS_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`;

const STYLES_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/>
        <w:sz w:val="22"/>
      </w:rPr>
    </w:rPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/>
    <w:basedOn w:val="Normal"/>
    <w:pPr><w:outlineLvl w:val="0"/></w:pPr>
    <w:rPr><w:b/><w:sz w:val="36"/><w:color w:val="0F172A"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading2">
    <w:name w:val="heading 2"/>
    <w:basedOn w:val="Normal"/>
    <w:pPr><w:outlineLvl w:val="1"/></w:pPr>
    <w:rPr><w:b/><w:sz w:val="26"/><w:color w:val="1D4ED8"/></w:rPr>
  </w:style>
</w:styles>`;

/**
 * Generates a genuine, standards-compliant .docx binary file on the fly
 * using JSZip so sample documents go through the exact same real DOCX pipeline.
 */
export async function generateSampleDocxBuffer(sampleId: string): Promise<ArrayBuffer> {
  const blocks = SAMPLE_CONTENT[sampleId] || SAMPLE_CONTENT['sample-contract'];

  const bodyXml = blocks
    .map((block) =>
      block.type === 'table'
        ? buildTableXml(block.headers, block.rows)
        : buildParagraphXml(block)
    )
    .join('\n');

  const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    ${bodyXml}
    <w:sectPr>
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1417" w:header="708" w:footer="708" w:gutter="0"/>
    </w:sectPr>
  </w:body>
</w:document>`;

  const zip = new JSZip();
  zip.file('[Content_Types].xml', CONTENT_TYPES_XML);
  zip.folder('_rels')?.file('.rels', RELS_XML);
  const wordFolder = zip.folder('word');
  wordFolder?.file('document.xml', documentXml);
  wordFolder?.file('styles.xml', STYLES_XML);
  wordFolder?.folder('_rels')?.file('document.xml.rels', WORD_RELS_XML);

  return zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' });
}
