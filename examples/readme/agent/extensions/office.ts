import office from "@vatsonai/eve-office";

export default office({
  locale: "en-US", // used when a spec names no locale
  recalc: "auto", // fill formula results with LibreOffice or IronCalc
  markHidden: true, // read_text marks hidden sheets, rows, slides and comments
});
