# Guia de Layout — pptxgenjs

Boas práticas para gerar apresentações PowerPoint com Node.js usando a biblioteca `pptxgenjs`.

---

## Regra principal: nunca sobrepor TextBox sobre Shape

**Problema:** Ao adicionar um `addShape()` com fundo colorido e depois um `addText()` nas mesmas coordenadas, o PowerPoint renderiza dois elementos sobrepostos — visualmente confuso e com problemas de edição.

**Solução correta:** use `addText()` com propriedade `fill` para criar caixas coloridas com texto em um único elemento.

```js
// ❌ ERRADO — TextBox sobre Shape
slide.addShape("rect", { x: 1, y: 1, w: 4, h: 1, fill: { color: "154360" } });
slide.addText("Título", { x: 1, y: 1, w: 4, h: 1, color: "FFFFFF" }); // sobreposto!

// ✅ CORRETO — único elemento
slide.addText("Título", {
  x: 1, y: 1, w: 4, h: 1,
  fill: { color: "154360" },   // fundo azul
  color: "FFFFFF",              // texto branco
  bold: true,
  valign: "middle",
  align: "center",
  fontFace: "Calibri",
});
```

---

## Quando usar `addShape()` sem texto

Use `addShape("rect", ...)` apenas para elementos puramente visuais sem texto — como barras de progresso, bordas decorativas, separadores.

```js
// Barra de progresso (shape puro, sem texto)
slide.addShape("rect", { x: 2, y: 3, w: 8, h: 0.4, fill: { color: "E0E0E0" } }); // fundo
slide.addShape("rect", { x: 2, y: 3, w: 6, h: 0.4, fill: { color: "27AE60" } }); // preenchimento

// Rótulo posicionado FORA da barra, nunca em cima
slide.addText("75%", { x: 10.1, y: 3, w: 0.8, h: 0.4, color: "27AE60", bold: true });
```

---

## Cores: apenas hex de 6 dígitos

```js
// ❌ ERRADO — 8 dígitos (alpha) não são suportados
fill: { color: "1A7A4A22" }  // quebra silenciosamente para #000000

// ✅ CORRETO — 6 dígitos
fill: { color: "1A7A4A" }

// Para simular transparência, use uma cor sólida equivalente
const VERDE_CLARO = "D5F5E3"; // equivalente a verde escuro com ~15% opacidade sobre branco
```

---

## Paleta de cores recomendada

```js
const C = {
  // Primárias
  azulEscuro:      "154360",
  azul:            "2E86C1",
  azulClaro:       "D6EAF8",
  verdeEscuro:     "1A7A4A",
  verde:           "27AE60",
  verdeClaro:      "D5F5E3",

  // Alertas
  laranja:         "E67E22",
  laranjaClaro:    "FDEBD0",
  vermelho:        "C0392B",
  vermelhoClaro:   "FADBD8",
  amarelo:         "F39C12",
  amareloClaro:    "FEF9E7",

  // Neutros
  cinzaEscuro:     "2C3E50",
  cinza:           "717D7E",
  cinzaClaro:      "F2F3F4",
  branco:          "FFFFFF",
  escuro:          "0D1B2A",
};
```

---

## Estrutura padrão de slide

```
┌─────────────────────────────────────────────────────┐  y=0
│  HEADER — box(titulo, fill=azulEscuro)              │  h=0.9
├─────────────────────────────────────────────────────┤  y=0.9
│  linha verde (rect, h=0.05)                         │  h=0.05
│  subtítulo (txt, sem fill)                          │  h=0.38
├─────────────────────────────────────────────────────┤  y=1.42
│                                                     │
│  CONTEÚDO                                           │
│                                                     │
│  (slides: 13.33 x 7.5 polegadas — LAYOUT_WIDE)     │
│                                                     │
├─────────────────────────────────────────────────────┤  y=7.2
│  RODAPÉ — box(texto, fill=escuro)                   │  h=0.3
└─────────────────────────────────────────────────────┘  y=7.5
```

---

## Helpers reutilizáveis

```js
// Caixa colorida com texto (elemento único — sem sobreposição)
function box(slide, texto, x, y, w, h, bgCor, txtCor, opts = {}) {
  slide.addText(texto, {
    x, y, w, h,
    fill: { color: bgCor },
    color: txtCor,
    fontFace: opts.font || "Calibri",
    fontSize: opts.size || 11,
    bold: opts.bold || false,
    italic: opts.italic || false,
    align: opts.align || "left",
    valign: "middle",
    margin: opts.margin !== undefined ? opts.margin : 8,
  });
}

// Shape sem texto
function rect(slide, x, y, w, h, cor) {
  slide.addShape("rect", { x, y, w, h, fill: { color: cor }, line: { color: cor } });
}

// Texto puro sem fundo
function txt(slide, texto, x, y, w, h, cor, opts = {}) {
  slide.addText(texto, {
    x, y, w, h,
    color: cor,
    fontFace: opts.font || "Calibri",
    fontSize: opts.size || 11,
    bold: opts.bold || false,
    italic: opts.italic || false,
    align: opts.align || "left",
    valign: "middle",
  });
}
```
