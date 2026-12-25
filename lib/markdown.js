// Turn Markdown or plain text into the HTML OneNote accepts (the reverse of toMarkdown in export.js).
import { marked } from "marked";
import { esc } from "./graph.js";

export const INPUT_FORMATS = ["html", "markdown", "text"];

// OneNote takes XHTML: close the void tags Markdown renderers leave open.
const xhtml = (html) => html.replace(/<(br|hr|img)\b([^>]*?)\s*\/?>/gi, "<$1$2 />");

// "- [ ] task" / "- [x] done" become OneNote to-do tags; everything else is GitHub-flavoured Markdown.
export function markdownToHtml(md) {
  const todos = md.replace(
    /^[ \t]*[-*+][ \t]+\[( |x|X)\][ \t]+(.*)$/gm,
    (_m, box, t) => `\n<p data-tag="${box === " " ? "to-do" : "to-do:completed"}">${marked.parseInline(t, { gfm: true })}</p>\n`
  );
  return xhtml(marked.parse(todos, { gfm: true, async: false }).trim());
}

// Paragraphs are separated by blank lines; single newlines become line breaks.
export const textToHtml = (t) =>
  t
    .split(/\r?\n[ \t]*\r?\n/)
    .map((p) => p.trim())
    .filter(Boolean)
    .map((p) => `<p>${esc(p).replace(/\r?\n/g, "<br />")}</p>`)
    .join("\n");

export function toBodyHtml(content, format = "html") {
  if (format === "markdown") return markdownToHtml(content);
  if (format === "text") return textToHtml(content);
  return content;
}
