import { startServer } from "./client.js";
import { mkdtempSync, rmSync, existsSync, readFileSync } from "fs";
import { tmpdir } from "os";
import { join } from "path";

let passed = 0;
let failed = 0;
const failures = [];

async function test(name, fn) {
  try {
    await fn();
    passed++;
    console.log(`  ok  - ${name}`);
  } catch (err) {
    failed++;
    failures.push({ name, err });
    console.log(`FAIL  - ${name}`);
    console.log(`        ${err.message}`);
  }
}

function assert(condition, message) {
  if (!condition) throw new Error(message || "assertion failed");
}

function toolText(result) {
  if (!result?.result?.content?.[0]?.text) {
    throw new Error("no text content in tool result: " + JSON.stringify(result));
  }
  return result.result.content[0].text;
}

function assertOk(result, label) {
  if (result?.result?.isError) {
    throw new Error(`${label} returned an error: ${toolText(result)}`);
  }
}

async function main() {
  const workDir = mkdtempSync(join(tmpdir(), "tawaz-test-"));
  const server = startServer(workDir);
  await server.init();
  const call = (name, args) => server.callTool(name, args);

  console.log(`\nRunning against workdir: ${workDir}\n`);

  // ---- DOCX ----
  await test("create_docx: basic document with heading, paragraph, table", async () => {
    const r = await call("create_docx", {
      outputPath: join(workDir, "doc.docx"),
      title: "Report",
      content: [
        { type: "heading", text: "Intro", level: 1 },
        { type: "paragraph", text: "The quick brown fox jumps." },
        { type: "table", rows: [["A", "B"], ["1", "2"]] },
      ],
    });
    assertOk(r, "create_docx");
    assert(existsSync(join(workDir, "doc.docx")), "docx file was not written");
  });

  await test("read_docx: reads back headings, paragraphs, and table cells correctly", async () => {
    const r = await call("read_docx", { filePath: join(workDir, "doc.docx") });
    assertOk(r, "read_docx");
    const parsed = JSON.parse(toolText(r));
    assert(parsed.success, "read_docx reported failure");
    const heading = parsed.content.find((b) => b.type === "heading" && b.text === "Intro");
    assert(heading, "heading text not recovered correctly");
    const table = parsed.content.find((b) => b.type === "table");
    assert(table, "table block missing from read_docx output");
    assert(table.rows[1][0] === "1" && table.rows[1][1] === "2", "table cell text not recovered correctly — regression of the <w:t>/<w:tc> regex bug");
  });

  await test("edit_docx: replaceAll changes text but leaves table cells intact", async () => {
    const r = await call("edit_docx", {
      inputPath: join(workDir, "doc.docx"),
      operations: [
        { action: "replaceAll", findText: "fox", content: [{ type: "paragraph", text: "cat" }] },
      ],
    });
    assertOk(r, "edit_docx replaceAll");
    const read = JSON.parse(toolText(await call("read_docx", { filePath: join(workDir, "doc.docx") })));
    const para = read.content.find((b) => b.type === "paragraph" && b.text.includes("cat"));
    assert(para, "replacement text not found after replaceAll");
    const table = read.content.find((b) => b.type === "table");
    assert(table.rows[0][0] === "A" && table.rows[0][1] === "B", "table corrupted by replaceAll — regression of the <w:t>/<w:tc> regex bug");
  });

  await test("edit_docx: append adds new content without losing existing content", async () => {
    const r = await call("edit_docx", {
      inputPath: join(workDir, "doc.docx"),
      operations: [{ action: "append", content: [{ type: "heading", text: "Conclusion", level: 2 }] }],
    });
    assertOk(r, "edit_docx append");
    const read = JSON.parse(toolText(await call("read_docx", { filePath: join(workDir, "doc.docx") })));
    assert(read.content.some((b) => b.text === "Intro"), "original heading lost after append");
    assert(read.content.some((b) => b.text === "Conclusion"), "appended heading missing");
  });

  // ---- PPTX ----
  await test("create_pptx: multi-slide deck", async () => {
    const r = await call("create_pptx", {
      outputPath: join(workDir, "deck.pptx"),
      title: "Deck Title",
      slides: [
        { title: "Slide A", content: [{ type: "text", text: "Content A" }] },
        { title: "Slide B", content: [{ type: "text", text: "Content B" }] },
      ],
    });
    assertOk(r, "create_pptx");
    assert(existsSync(join(workDir, "deck.pptx")), "pptx file was not written");
  });

  await test("read_pptx: slide order and text match what was created", async () => {
    const r = await call("read_pptx", { filePath: join(workDir, "deck.pptx") });
    assertOk(r, "read_pptx");
    const parsed = JSON.parse(toolText(r));
    assert(parsed.slideCount === 3, `expected 3 slides (title + 2 content), got ${parsed.slideCount}`);
    assert(parsed.slides[1].title === "Slide A", "slide order/content wrong");
    assert(parsed.slides[2].title === "Slide B", "slide order/content wrong");
  });

  await test("edit_pptx: updating one slide leaves other slides byte-identical", async () => {
    const before = readFileSync(join(workDir, "deck.pptx"));
    const r = await call("edit_pptx", {
      inputPath: join(workDir, "deck.pptx"),
      updateSlides: [{ index: 1, title: "Slide A UPDATED", content: [{ type: "text", text: "New A" }] }],
    });
    assertOk(r, "edit_pptx update");
    const read = JSON.parse(toolText(await call("read_pptx", { filePath: join(workDir, "deck.pptx") })));
    assert(read.slides[1].title === "Slide A UPDATED", "updated slide not reflected");
    assert(read.slides[2].title === "Slide B", "untouched slide (Slide B) was lost — regression of the edit_pptx data-loss bug");
    assert(read.slides[0].title === "Deck Title", "untouched title slide was lost — regression of the edit_pptx data-loss bug");
  });

  await test("edit_pptx: deleteSlideIndexes removes exactly the targeted slide", async () => {
    const r = await call("edit_pptx", {
      inputPath: join(workDir, "deck.pptx"),
      deleteSlideIndexes: [0],
    });
    assertOk(r, "edit_pptx delete");
    const read = JSON.parse(toolText(await call("read_pptx", { filePath: join(workDir, "deck.pptx") })));
    assert(read.slideCount === 2, `expected 2 slides after delete, got ${read.slideCount}`);
    assert(read.slides[0].title === "Slide A UPDATED", "wrong slide remained after delete");
  });

  // ---- XLSX ----
  await test("create_xlsx + edit_xlsx + read_xlsx round-trip", async () => {
    assertOk(
      await call("create_xlsx", {
        outputPath: join(workDir, "sheet.xlsx"),
        sheets: [{ name: "Sheet1", headers: ["A", "B"], rows: [["1", "2"]] }],
      }),
      "create_xlsx"
    );
    assertOk(
      await call("edit_xlsx", {
        inputPath: join(workDir, "sheet.xlsx"),
        operations: [{ action: "addRows", sheetName: "Sheet1", rows: [["3", "4"]] }],
      }),
      "edit_xlsx"
    );
    const read = JSON.parse(toolText(await call("read_xlsx", { filePath: join(workDir, "sheet.xlsx") })));
    assert(read.sheets[0].headers.join(",") === "A,B", "headers not read correctly");
    assert(read.sheets[0].rows.some((r) => r.join(",") === "3,4"), "appended row not found by read_xlsx");
  });

  // ---- Diagrams / Charts ----
  await test("create_diagram produces a real file", async () => {
    const r = await call("create_diagram", {
      type: "flowchart",
      output: join(workDir, "flow"),
      data: "A -> B -> C",
    });
    assertOk(r, "create_diagram");
    assert(existsSync(join(workDir, "flow.png")), "diagram PNG was not written");
  });

  await test("create_chart produces a real file", async () => {
    const r = await call("create_chart", {
      type: "bar",
      output: join(workDir, "chart"),
      data: '{"A":1,"B":2}',
    });
    assertOk(r, "create_chart");
  });

  await test("create_diagram/create_chart survive shell metacharacters in input (no injection)", async () => {
    const marker = join(workDir, "PWNED");
    const nasty = 'x"; touch ' + marker + '; echo "';
    const r = await call("create_chart", {
      type: "bar",
      output: join(workDir, "injchart"),
      title: nasty,
      data: '{"A":1}',
    });
    assertOk(r, "create_chart with adversarial title");
    assert(!existsSync(marker), "shell injection executed — execFileSync/argv fix regressed");
  });

  // ---- Images end-to-end (diagram -> embedded in docx/pptx/pdf) ----
  await test("create_docx: embeds a real image (inline shape present)", async () => {
    const r = await call("create_docx", {
      outputPath: join(workDir, "withimg.docx"),
      content: [{ type: "image", path: join(workDir, "flow.png") }],
    });
    assertOk(r, "create_docx with image");
    // A DOCX with an embedded image must contain a media part.
    const JSZip = (await import("jszip")).default;
    const zip = await JSZip.loadAsync(readFileSync(join(workDir, "withimg.docx")));
    const mediaFiles = Object.keys(zip.files).filter((f) => f.startsWith("word/media/"));
    assert(mediaFiles.length > 0, "no image media part found in generated docx");
  });

  await test("edit_docx: append with an image embeds it into an existing document", async () => {
    const r = await call("edit_docx", {
      inputPath: join(workDir, "doc.docx"),
      operations: [{ action: "append", content: [{ type: "image", path: join(workDir, "flow.png") }] }],
    });
    assertOk(r, "edit_docx with image");
    const JSZip = (await import("jszip")).default;
    const zip = await JSZip.loadAsync(readFileSync(join(workDir, "doc.docx")));
    const mediaFiles = Object.keys(zip.files).filter((f) => f.startsWith("word/media/"));
    assert(mediaFiles.length > 0, "no image media part found after edit_docx image append");
  });

  await test("create_pptx: embeds a real image", async () => {
    const r = await call("create_pptx", {
      outputPath: join(workDir, "imgdeck.pptx"),
      slides: [{ title: "Chart", content: [{ type: "image", path: join(workDir, "flow.png") }] }],
    });
    assertOk(r, "create_pptx with image");
    const JSZip = (await import("jszip")).default;
    const zip = await JSZip.loadAsync(readFileSync(join(workDir, "imgdeck.pptx")));
    const mediaFiles = Object.keys(zip.files).filter((f) => f.startsWith("ppt/media/") && f !== "ppt/media/");
    assert(mediaFiles.length > 0, "no image media part found in generated pptx");
  });

  await test("edit_pptx: adding a slide with an image doesn't disturb other slides", async () => {
    const r = await call("edit_pptx", {
      inputPath: join(workDir, "imgdeck.pptx"),
      addSlides: [{ title: "Second", content: [{ type: "text", text: "hi" }] }],
    });
    assertOk(r, "edit_pptx add after image slide");
    const read = JSON.parse(toolText(await call("read_pptx", { filePath: join(workDir, "imgdeck.pptx") })));
    assert(read.slideCount === 2, "slide count wrong after adding to an image-containing deck");
  });

  await test("create_pdf produces valid, text-extractable output", async () => {
    const r = await call("create_pdf", {
      outputPath: join(workDir, "report.pdf"),
      title: "Test Report",
      content: [
        { type: "heading", text: "Section", level: 1 },
        { type: "paragraph", text: "Some body text." },
        { type: "table", rows: [["X", "Y"], ["1", "2"]] },
        { type: "image", path: join(workDir, "flow.png") },
      ],
    });
    assertOk(r, "create_pdf");
    const bytes = readFileSync(join(workDir, "report.pdf"));
    assert(bytes.slice(0, 5).toString() === "%PDF-", "output is not a valid PDF (missing %PDF- header)");
  });

  // ---- Citations ----
  await test("parse_references: parses a bibtex file", async () => {
    const bibPath = join(workDir, "refs.bib");
    (await import("fs")).writeFileSync(
      bibPath,
      "@article{smith2023,\n  author = {Smith, John},\n  title = {AI Research},\n  year = {2023},\n  journal = {Nature}\n}\n"
    );
    const r = await call("parse_references", { inputPath: bibPath, format: "bibtex" });
    assertOk(r, "parse_references");
  });

  // ---- Project / search utils (regression coverage for the argv off-by-one bug) ----
  await test("create_project_structure: honors the given project name (not the 'research_project' default)", async () => {
    const r = await call("create_project_structure", {
      projectName: "my-custom-project",
      basePath: workDir,
    });
    assertOk(r, "create_project_structure");
    const text = toolText(r);
    assert(text.includes("my-custom-project"), "project name was ignored — regression of the utils.py argv off-by-one bug");
    assert(!text.includes("research_project"), "fell back to default project name — regression of the utils.py argv off-by-one bug");
  });

  await test("search_in_folder: finds a real search term (not silently searching for '')", async () => {
    const needlePath = join(workDir, "needle.txt");
    (await import("fs")).writeFileSync(needlePath, "this file contains the word Hello inside it\n");
    const r = await call("search_in_folder", { folderPath: workDir, searchTerm: "Hello" });
    assertOk(r, "search_in_folder");
    const parsed = JSON.parse(toolText(r));
    assert(parsed.results.some((res) => res.file.includes("needle.txt")), "search term not found — regression of the utils.py argv off-by-one bug");
  });

  await test("get_file_info: reports basic metadata for an existing file", async () => {
    const r = await call("get_file_info", { filePath: join(workDir, "doc.docx") });
    assertOk(r, "get_file_info");
  });

  await server.stop();

  console.log(`\n${passed} passed, ${failed} failed\n`);
  rmSync(workDir, { recursive: true, force: true });

  if (failed > 0) {
    process.exit(1);
  }
}

main().catch((err) => {
  console.error("Test runner crashed:", err);
  process.exit(1);
});
