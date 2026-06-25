import JSZip from "jszip";
import * as XLSX from "xlsx";
import Docxtemplater from "docxtemplater";
import PizZip from "pizzip";

// @ts-ignore
import InspectModule from "docxtemplater/js/inspect-module";

export interface ProcessedTemplate {
  filename: string;
  fileType: string;
  tags: string[];
  generate: (data: Record<string, string>) => Promise<Blob>;
}

// Regex universal para extrair {tag} ou {{tag}}, ignorando conteúdo com tags HTML/XML (<...>)
export function extractTagsFromString(str: string): string[] {
  const tags: string[] = [];
  const regex = /\{+([^{}]+)\}+/g;
  let match;
  while ((match = regex.exec(str)) !== null) {
    const tag = match[1].trim();
    if (!tag.includes("<") && !tag.includes(">")) {
      tags.push(tag);
    }
  }
  return Array.from(new Set(tags));
}

// Substitui os marcadores em uma string com base no dicionário de dados
export function replaceTagsInString(str: string, data: Record<string, string>): string {
  return str.replace(/\{+([^{}]+)\}+/g, (fullMatch, tagName) => {
    const key = tagName.trim();
    return data[key] !== undefined ? data[key] : fullMatch;
  });
}

// Determinar o tipo de arquivo por extensão
export function getFileType(filename: string): string {
  const ext = filename.split(".").pop()?.toLowerCase() || "";
  return ext;
}

// Função principal de processamento de templates
export async function processTemplate(
  file: File
): Promise<ProcessedTemplate> {
  const filename = file.name;
  const fileType = getFileType(filename);
  const arrayBuffer = await file.arrayBuffer();

  switch (fileType) {
    case "docx": {
      // Usando pizzip e docxtemplater para Word (.docx)
      const zip = new PizZip(arrayBuffer);
      const inspectModule = new InspectModule();
      const doc = new Docxtemplater(zip, {
        modules: [inspectModule],
        paragraphLoop: true,
        linebreaks: true,
      });

      doc.compile();
      const tagsObj = inspectModule.getAllTags();
      const tags = Object.keys(tagsObj).filter(tag => tag && typeof tag === "string");

      const generate = async (data: Record<string, string>): Promise<Blob> => {
        const renderZip = new PizZip(arrayBuffer);
        const renderDoc = new Docxtemplater(renderZip, {
          paragraphLoop: true,
          linebreaks: true,
        });
        renderDoc.render(data);
        const out = renderDoc.getZip().generate({
          type: "blob",
          mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        });
        return out;
      };

      return { filename, fileType, tags, generate };
    }

    case "xlsx":
    case "ods": {
      // Usando SheetJS (xlsx) para planilhas (.xlsx, .ods)
      const workbook = XLSX.read(new Uint8Array(arrayBuffer), { type: "array" });
      const tagsSet = new Set<string>();

      // Mapear todas as células para encontrar marcadores
      for (const sheetName of workbook.SheetNames) {
        const sheet = workbook.Sheets[sheetName];
        for (const cellAddress in sheet) {
          if (cellAddress.startsWith("!")) continue;
          const cell = sheet[cellAddress];
          if (cell && typeof cell.v === "string") {
            const foundTags = extractTagsFromString(cell.v);
            foundTags.forEach(tag => tagsSet.add(tag));
          }
        }
      }

      const tags = Array.from(tagsSet);

      const generate = async (data: Record<string, string>): Promise<Blob> => {
        // Recarregar o workbook original para não corromper escritas anteriores
        const writeWorkbook = XLSX.read(new Uint8Array(arrayBuffer), { type: "array" });
        for (const sheetName of writeWorkbook.SheetNames) {
          const sheet = writeWorkbook.Sheets[sheetName];
          for (const cellAddress in sheet) {
            if (cellAddress.startsWith("!")) continue;
            const cell = sheet[cellAddress];
            if (cell && typeof cell.v === "string") {
              const updatedVal = replaceTagsInString(cell.v, data);
              cell.v = updatedVal;
              // Também tenta atualizar o valor numérico se aplicável, ou mantém string
              if (cell.t === "n" && isNaN(Number(updatedVal))) {
                cell.t = "s"; // Altera o tipo para string se não for mais um número
              }
              if (cell.w) {
                cell.w = replaceTagsInString(cell.w, data);
              }
            }
          }
        }

        const outArray = XLSX.write(writeWorkbook, {
          type: "array",
          bookType: fileType === "ods" ? "ods" : "xlsx",
        });

        const mimeType =
          fileType === "ods"
            ? "application/vnd.oasis.opendocument.spreadsheet"
            : "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

        return new Blob([outArray], { type: mimeType });
      };

      return { filename, fileType, tags, generate };
    }

    case "odt": {
      // Usando JSZip para descompactar e substituir no XML de arquivos .odt
      const zip = await JSZip.loadAsync(arrayBuffer);
      const filesToProcess = ["content.xml", "styles.xml", "meta.xml"];
      const tagsSet = new Set<string>();

      for (const xmlFile of filesToProcess) {
        const fileInZip = zip.file(xmlFile);
        if (fileInZip) {
          const content = await fileInZip.async("string");
          const foundTags = extractTagsFromString(content);
          foundTags.forEach(tag => tagsSet.add(tag));
        }
      }

      const tags = Array.from(tagsSet);

      const generate = async (data: Record<string, string>): Promise<Blob> => {
        const writeZip = await JSZip.loadAsync(arrayBuffer);
        for (const xmlFile of filesToProcess) {
          const fileInZip = writeZip.file(xmlFile);
          if (fileInZip) {
            const content = await fileInZip.async("string");
            const updatedContent = replaceTagsInString(content, data);
            writeZip.file(xmlFile, updatedContent);
          }
        }
        const outBlob = await writeZip.generateAsync({
          type: "blob",
          mimeType: "application/vnd.oasis.opendocument.text",
        });
        return outBlob;
      };

      return { filename, fileType, tags, generate };
    }

    case "txt":
    case "csv":
    case "md": {
      // Arquivos de texto simples
      const decoder = new TextDecoder("utf-8");
      const textContent = decoder.decode(arrayBuffer);
      const tags = extractTagsFromString(textContent);

      const generate = async (data: Record<string, string>): Promise<Blob> => {
        const updatedText = replaceTagsInString(textContent, data);
        const encoder = new TextEncoder();
        const outArray = encoder.encode(updatedText);
        return new Blob([outArray], { type: "text/plain;charset=utf-8" });
      };

      return { filename, fileType, tags, generate };
    }

    default:
      throw new Error(`O formato de arquivo .${fileType} não é suportado pelo preenchedor.`);
  }
}
