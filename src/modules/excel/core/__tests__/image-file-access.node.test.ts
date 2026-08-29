import { mkdtemp, mkdir, rm, symlink, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";

import { Image, Workbook } from "@excel/index";
import { WorkbookWriter } from "@excel/stream/workbook-writer";
import { afterEach, beforeEach, describe, expect, it } from "vitest";

const PNG_BYTES = new Uint8Array([0x89, 0x50, 0x4e, 0x47]);

describe("filename-based image access (CVE-2026-78208 arbitrary-read class)", () => {
  let testRoot: string;
  let allowedRoot: string;
  let allowedImage: string;
  let outsideImage: string;

  beforeEach(async () => {
    testRoot = await mkdtemp(join(tmpdir(), "documonster-image-access-"));
    allowedRoot = join(testRoot, "allowed");
    const outsideRoot = join(testRoot, "outside");
    await mkdir(allowedRoot);
    await mkdir(outsideRoot);
    allowedImage = join(allowedRoot, "image.png");
    outsideImage = join(outsideRoot, "secret.png");
    await writeFile(allowedImage, PNG_BYTES);
    await writeFile(outsideImage, PNG_BYTES);
  });

  afterEach(async () => {
    await rm(testRoot, { recursive: true, force: true });
  });

  function createImageWorkbook(filename: string) {
    const workbook = Workbook.create();
    const worksheet = Workbook.addWorksheet(workbook, "Images");
    Image.place(worksheet, Image.add(workbook, { filename, extension: "png" }), "A1:B2");
    return workbook;
  }

  it("denies local file reads unless roots are explicitly configured", async () => {
    await expect(Workbook.toBuffer(createImageWorkbook(allowedImage))).rejects.toThrow(
      "allowedImageFileRoots"
    );
  });

  it("allows files contained by an explicitly configured real root", async () => {
    await expect(
      Workbook.toBuffer(createImageWorkbook(allowedImage), {
        allowedImageFileRoots: [allowedRoot]
      })
    ).resolves.toBeInstanceOf(Uint8Array);
  });

  it("rejects paths and symbolic links that escape an allowed root", async () => {
    await expect(
      Workbook.toBuffer(createImageWorkbook(outsideImage), {
        allowedImageFileRoots: [allowedRoot]
      })
    ).rejects.toThrow("outside the allowed roots");

    const linkedImage = join(allowedRoot, "linked-secret.png");
    await symlink(outsideImage, linkedImage);
    await expect(
      Workbook.toBuffer(createImageWorkbook(linkedImage), {
        allowedImageFileRoots: [allowedRoot]
      })
    ).rejects.toThrow("outside the allowed roots");
  });

  it("applies the same policy to the streaming XLSX writer", async () => {
    const denied = new WorkbookWriter();
    const deniedSheet = denied.addWorksheet("Images");
    deniedSheet.addImage(denied.addImage({ filename: allowedImage, extension: "png" }), "A1:B2");
    deniedSheet.commit();
    await expect(denied.commit()).rejects.toThrow("allowedImageFileRoots");

    const allowed = new WorkbookWriter({ allowedImageFileRoots: [allowedRoot] });
    const allowedSheet = allowed.addWorksheet("Images");
    allowedSheet.addImage(allowed.addImage({ filename: allowedImage, extension: "png" }), "A1:B2");
    allowedSheet.commit();
    await expect(allowed.commit()).resolves.toBeUndefined();
  });
});
