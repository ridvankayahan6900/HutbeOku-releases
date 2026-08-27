// T.C. Brüksel Büyükelçiliği - Sosyal İşler Müşavirliği
// İzin Kayıt Defteri (yazdırılabilir .docx şablonu)

const fs = require("fs");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  WidthType, AlignmentType, BorderStyle, VerticalAlign, HeightRule,
  PageOrientation, PageBreak, Header, Footer, PageNumber,
  TableLayoutType, ShadingType,
} = require("docx");

// ---------------------------------------------------------------- ayarlar
const SAYFA_ADEDI = 20;      // kayıt sayfası adedi
const SATIR_ADEDI = 15;      // her sayfadaki kayıt satırı adedi
const SATIR_YUKSEKLIGI = 600; // twip (~1,06 cm)

const KURUM_UST = "T.C. BRÜKSEL BÜYÜKELÇİLİĞİ";
const KURUM_ALT = "Sosyal İşler Müşavirliği";
const DEFTER_ADI = "İzin Kayıt Defteri";

const KIRMIZI = "C00000";
const KUTU = "☐"; // ☐

// Sütun genişlikleri (twip) — toplam 15704 = A4 yatay - 2x1cm kenar boşluğu
const W = {
  sira: 700, kayit: 1150, ad: 2600, yil: 800, bas: 1250, don: 1250,
  toplam: 1000, kalan: 1100, tur: 2900, ankara: 2954,
};
const KOLONLAR = [W.sira, W.kayit, W.ad, W.yil, W.bas, W.don, W.toplam, W.kalan, W.tur, W.ankara];
const TABLO_GENISLIGI = KOLONLAR.reduce((a, b) => a + b, 0);

const BASLIKLAR = [
  "Sıra No", "Kayıt Tarihi", "Adı Soyadı", "İzin Yılı", "Başlangıç Tarihi",
  "Dönüş Tarihi", "İzin Toplamı", "Kalan İzin Toplamı", "İzin Türü",
  "4/B Sözleşmeli Personel\nAnkara'ya Bildirildi mi?",
];

// ---------------------------------------------------------------- yardımcılar
const cizgi = { style: BorderStyle.SINGLE, size: 6, color: "000000" };
const kenarlik = { top: cizgi, bottom: cizgi, left: cizgi, right: cizgi };
const kenarliksiz = {
  top: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
  bottom: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
  left: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
  right: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
};

function p(metin, opt = {}) {
  return new Paragraph({
    alignment: opt.hiza || AlignmentType.CENTER,
    spacing: { before: opt.once || 0, after: opt.sonra || 0, line: opt.satir || 240, lineRule: "auto" },
    children: [new TextRun({
      text: metin,
      bold: opt.kalin || false,
      size: opt.boyut || 20,
      color: opt.renk || "000000",
      font: opt.font,
    })],
  });
}

function baslikHucresi(metin, genislik) {
  const satirlar = metin.split("\n");
  return new TableCell({
    width: { size: genislik, type: WidthType.DXA },
    borders: kenarlik,
    verticalAlign: VerticalAlign.CENTER,
    margins: { top: 40, bottom: 40, left: 40, right: 40 },
    shading: { type: ShadingType.CLEAR, fill: "FFFFFF", color: "auto" },
    children: satirlar.map((s) => p(s, { kalin: true, boyut: 14, renk: KIRMIZI, satir: 200 })),
  });
}

// "Yıllık ☐  Mazeret ☐  Hastalık ☐  Ücretsiz ☐"
function secenekParagrafi(secenekler) {
  const cocuklar = [];
  secenekler.forEach((s, i) => {
    cocuklar.push(new TextRun({ text: (i ? "   " : "") + s + " ", size: 12 }));
    cocuklar.push(new TextRun({ text: KUTU, size: 14, font: "DejaVu Sans" }));
  });
  return new Paragraph({
    alignment: AlignmentType.LEFT,
    spacing: { before: 0, after: 0, line: 200, lineRule: "auto" },
    children: cocuklar,
  });
}

function bosHucre(genislik) {
  return new TableCell({
    width: { size: genislik, type: WidthType.DXA },
    borders: kenarlik,
    verticalAlign: VerticalAlign.CENTER,
    margins: { top: 30, bottom: 30, left: 60, right: 60 },
    children: [new Paragraph({ spacing: { before: 0, after: 0 }, children: [] })],
  });
}

function secenekHucresi(genislik, secenekler, ekSatir) {
  const cocuklar = [secenekParagrafi(secenekler)];
  if (ekSatir) {
    cocuklar.push(new Paragraph({
      alignment: AlignmentType.LEFT,
      spacing: { before: 30, after: 0, line: 200, lineRule: "auto" },
      children: [new TextRun({ text: ekSatir, size: 12 })],
    }));
  }
  return new TableCell({
    width: { size: genislik, type: WidthType.DXA },
    borders: kenarlik,
    verticalAlign: VerticalAlign.CENTER,
    margins: { top: 30, bottom: 30, left: 60, right: 60 },
    children: cocuklar,
  });
}

function baslikSatiri() {
  return new TableRow({
    tableHeader: true,
    height: { value: 640, rule: HeightRule.ATLEAST },
    children: BASLIKLAR.map((b, i) => baslikHucresi(b, KOLONLAR[i])),
  });
}

function kayitSatiri() {
  return new TableRow({
    height: { value: SATIR_YUKSEKLIGI, rule: HeightRule.ATLEAST },
    children: [
      bosHucre(W.sira), bosHucre(W.kayit), bosHucre(W.ad), bosHucre(W.yil),
      bosHucre(W.bas), bosHucre(W.don), bosHucre(W.toplam), bosHucre(W.kalan),
      secenekHucresi(W.tur, ["Yıllık", "Mazeret", "Hastalık", "Ücretsiz"]),
      secenekHucresi(W.ankara, ["Evet", "Hayır", "Kapsam dışı"], "Bildirim tarihi: …………………"),
    ],
  });
}

function kayitTablosu() {
  const satirlar = [baslikSatiri()];
  for (let i = 0; i < SATIR_ADEDI; i++) satirlar.push(kayitSatiri());
  return new Table({
    columnWidths: KOLONLAR,
    width: { size: TABLO_GENISLIGI, type: WidthType.DXA },
    layout: TableLayoutType.FIXED,
    rows: satirlar,
  });
}

// ---------------------------------------------------------------- üst bilgi
function ustBilgi() {
  const kutuGenisligi = 1800;
  const ortaGenislik = TABLO_GENISLIGI - 2 * kutuGenisligi;

  const sayfaKutusu = new TableCell({
    width: { size: kutuGenisligi, type: WidthType.DXA },
    borders: kenarliksiz,
    verticalAlign: VerticalAlign.CENTER,
    children: [
      new Table({
        columnWidths: [kutuGenisligi],
        width: { size: kutuGenisligi, type: WidthType.DXA },
        layout: TableLayoutType.FIXED,
        rows: [new TableRow({
          height: { value: 420, rule: HeightRule.ATLEAST },
          children: [new TableCell({
            width: { size: kutuGenisligi, type: WidthType.DXA },
            borders: kenarlik,
            verticalAlign: VerticalAlign.CENTER,
            children: [new Paragraph({
              alignment: AlignmentType.CENTER,
              spacing: { before: 0, after: 0 },
              children: [
                new TextRun({ text: "Sayfa : ", bold: true, size: 18 }),
                new TextRun({ children: [PageNumber.CURRENT], bold: true, size: 18 }),
              ],
            })],
          })],
        })],
      }),
    ],
  });

  return new Header({
    children: [
      new Table({
        columnWidths: [kutuGenisligi, ortaGenislik, kutuGenisligi],
        width: { size: TABLO_GENISLIGI, type: WidthType.DXA },
        layout: TableLayoutType.FIXED,
        borders: kenarliksiz,
        rows: [new TableRow({
          children: [
            new TableCell({
              width: { size: kutuGenisligi, type: WidthType.DXA },
              borders: kenarliksiz,
              children: [new Paragraph({ spacing: { before: 0, after: 0 }, children: [] })],
            }),
            new TableCell({
              width: { size: ortaGenislik, type: WidthType.DXA },
              borders: kenarliksiz,
              verticalAlign: VerticalAlign.CENTER,
              children: [
                p(KURUM_UST, { kalin: true, boyut: 22, satir: 240 }),
                p(KURUM_ALT, { kalin: true, boyut: 20, satir: 240 }),
                p(DEFTER_ADI, { kalin: true, boyut: 20, satir: 240 }),
              ],
            }),
            sayfaKutusu,
          ],
        })],
      }),
      new Paragraph({ spacing: { before: 0, after: 0 }, children: [] }),
    ],
  });
}

function altBilgi() {
  return new Footer({
    children: [
      new Paragraph({
        alignment: AlignmentType.LEFT,
        spacing: { before: 0, after: 0 },
        children: [new TextRun({
          text: "4/B sözleşmeli personelin kullandığı izinler, ilgili mevzuat gereği Ankara'ya (Bakanlığa) bildirilir; " +
                "bildirim durumu son sütuna işlenir. Kadrolu / sözleşmeli olmayan personel için \"Kapsam dışı\" seçeneği işaretlenir.",
          size: 12, italics: true, color: "444444",
        })],
      }),
    ],
  });
}

// ---------------------------------------------------------------- kapak
function kapakBolumu() {
  const nokta = "……………………………………";
  return {
    properties: {
      page: {
        size: { width: 11906, height: 16838, orientation: PageOrientation.LANDSCAPE },
        margin: { top: 1134, bottom: 851, left: 1134, right: 1134 },
      },
      titlePage: false,
    },
    headers: { default: new Header({ children: [new Paragraph({ children: [] })] }) },
    footers: { default: new Footer({ children: [new Paragraph({ children: [] })] }) },
    children: [
      p("", { sonra: 1400 }),
      p("T.C.", { kalin: true, boyut: 28, sonra: 120 }),
      p(KURUM_UST.replace("T.C. ", ""), { kalin: true, boyut: 28, sonra: 120 }),
      p(KURUM_ALT.toLocaleUpperCase("tr-TR"), { kalin: true, boyut: 26, sonra: 700 }),
      p(DEFTER_ADI.toLocaleUpperCase("tr-TR"), { kalin: true, boyut: 40, renk: KIRMIZI, sonra: 800 }),
      p("Defter No : " + nokta + "          Yılı : " + nokta, { boyut: 22, sonra: 240 }),
      p("Başlangıç Tarihi : " + nokta + "          Bitiş Tarihi : " + nokta, { boyut: 22, sonra: 800 }),
      p("Bu defter " + SAYFA_ADEDI + " (" + sayiYazi(SAYFA_ADEDI) + ") sayfadan ibaret olup, her sayfası sıra numarası ile numaralandırılmıştır.",
        { boyut: 20, sonra: 700 }),
      new Paragraph({
        alignment: AlignmentType.RIGHT,
        spacing: { before: 0, after: 60 },
        children: [new TextRun({ text: "Tasdik Eden", bold: true, size: 20 })],
      }),
      new Paragraph({
        alignment: AlignmentType.RIGHT,
        spacing: { before: 0, after: 60 },
        children: [new TextRun({ text: nokta, size: 20 })],
      }),
      new Paragraph({
        alignment: AlignmentType.RIGHT,
        spacing: { before: 0, after: 0 },
        children: [new TextRun({ text: "Sosyal İşler Müşaviri", size: 20 })],
      }),
    ],
  };
}

function sayiYazi(n) {
  const birler = ["", "Bir", "İki", "Üç", "Dört", "Beş", "Altı", "Yedi", "Sekiz", "Dokuz"];
  const onlar = ["", "On", "Yirmi", "Otuz", "Kırk", "Elli", "Altmış", "Yetmiş", "Seksen", "Doksan"];
  if (n < 10) return birler[n];
  if (n < 100) return (onlar[Math.floor(n / 10)] + " " + birler[n % 10]).trim();
  return String(n);
}

// ---------------------------------------------------------------- kayıt bölümü
function kayitBolumu() {
  const cocuklar = [];
  for (let s = 0; s < SAYFA_ADEDI; s++) {
    cocuklar.push(kayitTablosu());
    if (s < SAYFA_ADEDI - 1) {
      cocuklar.push(new Paragraph({
        spacing: { before: 0, after: 0, line: 20, lineRule: "exact" },
        children: [new PageBreak()],
      }));
    } else {
      cocuklar.push(new Paragraph({ spacing: { before: 0, after: 0, line: 20, lineRule: "exact" }, children: [] }));
    }
  }
  return {
    properties: {
      page: {
        size: { width: 11906, height: 16838, orientation: PageOrientation.LANDSCAPE },
        margin: { top: 1560, bottom: 660, left: 567, right: 567, header: 340, footer: 260 },
        pageNumbers: { start: 1 },
      },
    },
    headers: { default: ustBilgi() },
    footers: { default: altBilgi() },
    children: cocuklar,
  };
}

// ---------------------------------------------------------------- belge
const doc = new Document({
  creator: "Sosyal İşler Müşavirliği",
  title: KURUM_UST + " " + KURUM_ALT + " " + DEFTER_ADI,
  description: "İzin Kayıt Defteri",
  styles: {
    default: {
      document: {
        run: { font: "Times New Roman", size: 20, language: { value: "tr-TR" } },
        paragraph: { spacing: { before: 0, after: 0, line: 240, lineRule: "auto" } },
      },
    },
  },
  sections: [kapakBolumu(), kayitBolumu()],
});

Packer.toBuffer(doc).then((buf) => {
  fs.writeFileSync(process.argv[2] || "izin-defteri.docx", buf);
  console.log("yazıldı:", process.argv[2] || "izin-defteri.docx", buf.length, "bayt");
});
