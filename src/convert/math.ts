/**
 * Word equations (OMML) <-> LaTeX for a pragmatic subset (no third-party converters; Microsoft's MML2OMML.XSL
 * is not redistributable and mathml2omml is LGPL). Anything outside the subset makes the converter return null,
 * and the caller keeps the equation as an opaque placeholder.
 */
export {OMML_NS, W_NS, OMML_PKG_NAMESPACES} from "./math/symbols";
export {ommlToLatex, ommlSignature, type MathLatex} from "./math/omml-reader";
export {latexToOmml} from "./math/latex-writer";
