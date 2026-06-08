export const TITLE = "May 2026 — Eyni gün fərqli Ambulator kartlarda səhv aparılmış qeydiyyatlar";

export const XS_DATES = [
  "01.05", "02.05", "03.05", "04.05", "05.05",
  "06.05", "07.05", "08.05", "09.05", "11.05",
  "12.05", "18.05", "19.05", "20.05", "21.05",
  "22.05", "23.05", "25.05", "26.05", "31.05",
];

export interface PersonRow {
  ad: string;
  gunler: (number | null)[];
  cem: number;
}

export const XASTE_XIDMETLERI: PersonRow[] = [
  { ad: "Ağayeva Elnurə", gunler: [null,1,null,null,null,null,null,null,null,null,null,1,null,null,null,null,null,1,null,null], cem: 3 },
  { ad: "Ağayeva Əsmər", gunler: [null,null,null,null,null,null,null,null,null,null,null,null,null,null,1,1,null,null,null,null], cem: 2 },
  { ad: "Əliyeva Amaliya", gunler: [1,null,null,null,1,null,null,null,null,null,null,null,null,null,null,null,null,null,null,null], cem: 2 },
  { ad: "Əliyeva Aysel", gunler: [null,2,null,1,null,null,null,3,null,1,null,null,null,null,null,null,null,null,1,null], cem: 8 },
  { ad: "Mehtiyeva Qərənfil", gunler: [null,1,null,null,1,null,null,null,null,null,null,null,null,null,null,null,null,null,null,null], cem: 2 },
  { ad: "Baxışova Sevinc", gunler: [null,null,1,null,null,null,1,null,null,null,1,null,null,null,null,null,null,null,null,1], cem: 4 },
  { ad: "Fərəyeva Elnarə", gunler: [null,null,null,null,null,null,null,null,null,null,null,1,1,3,null,null,null,null,null,null], cem: 5 },
  { ad: "Nuriyeva Gülnaz", gunler: [null,null,null,null,null,null,null,null,null,1,1,1,null,null,1,1,1,1,null,null], cem: 7 },
  { ad: "İsmayılova Fidan", gunler: [null,null,null,null,null,null,null,null,null,null,null,null,null,1,null,null,null,null,null,null], cem: 1 },
  { ad: "Allahverdiyeva Sevinc", gunler: [null,null,null,null,null,null,null,null,null,null,null,null,null,1,null,null,null,null,null,null], cem: 1 },
  { ad: "Rüstəmli Nərmin", gunler: [null,null,null,null,null,null,null,null,null,null,1,null,null,1,null,null,null,null,null,null], cem: 2 },
  { ad: "Sultanova Fidan", gunler: [null,null,null,null,null,null,null,null,null,null,null,null,null,null,1,null,null,null,null,null], cem: 1 },
  { ad: "Rəşidova Çiçək", gunler: [null,null,null,null,null,null,null,null,null,null,null,null,null,null,null,null,null,1,null,null], cem: 1 },
  { ad: "Abasova Nərmin", gunler: [null,null,1,null,null,null,null,null,null,null,null,null,null,null,null,null,null,null,null,null], cem: 1 },
  { ad: "Novruzova Nərmin", gunler: [null,null,null,1,null,null,null,null,null,null,null,null,null,null,null,null,null,null,null,null], cem: 1 },
  { ad: "Behbudova Nigar", gunler: [null,null,null,null,1,1,null,null,null,null,null,null,null,null,null,null,null,null,null,null], cem: 2 },
  { ad: "Axundova Fərqanə", gunler: [null,null,null,null,null,null,1,null,null,null,null,null,null,null,null,null,null,null,null,null], cem: 1 },
  { ad: "Zeynalova Nigar", gunler: [null,null,null,null,null,null,null,null,1,null,null,null,null,null,null,null,null,null,null,null], cem: 1 },
];

export const SIGORTA_DATES = [
  "01.05", "12.05", "15.05", "21.05", "25.05", "26.05", "27.05",
];

export const SIGORTA: PersonRow[] = [
  { ad: "Ağayeva Elnurə", gunler: [null,null,null,1,null,null,null], cem: 1 },
  { ad: "Cavanşir Günay", gunler: [null,1,1,null,1,null,null], cem: 3 },
  { ad: "Zülalova Nuray", gunler: [null,null,null,null,null,2,null], cem: 2 },
  { ad: "İsmayılova Günel", gunler: [1,null,null,null,null,1,null], cem: 2 },
  { ad: "Abdullayeva Elnurə", gunler: [null,null,null,null,null,null,1], cem: 1 },
];
