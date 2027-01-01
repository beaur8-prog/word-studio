import { constants, createReadStream } from 'node:fs';
import { copyFile, open, readFile, unlink } from 'node:fs/promises';
import { createInterface } from 'node:readline';

export const baselineKey = (file) => file.fixture || file.sha256;

// Keep the original JSON schema. One compact source per line lets the next
// audit index a large baseline without retaining all of its geometric checks.
export async function startReport(file, metadata) {
  const partial = file + '.partial';
  const handle = await open(partial, 'wx', 0o600);
  const { files, missingBaseline, ...head } = metadata;
  try {
    await handle.writeFile(JSON.stringify(head).slice(0, -1) + ',"files":[\n');
  } catch (error) {
    await handle.close();
    throw error;
  }
  let first = true;
  return {
    async record(result) {
      await handle.writeFile((first ? '' : ',\n') + JSON.stringify(result));
      first = false;
      // Retain only the aggregates needed for the human-readable report.
      for (const row of result.records ?? []) {
        for (const entry of [row.comparison, row.driftFromSaveOne]) {
          if (!entry) continue;
          delete entry.sheets;
          for (const category of [entry.paragraphs, entry.tables, entry.pictures]) {
            if (!category) continue;
            delete category.checks;
            delete category.unmatchedSource;
            delete category.unmatchedOutput;
          }
        }
        if (row.regressions) {
          row.regressionCount = row.regressions.length;
          delete row.regressions;
        }
      }
    },
    async finish(missing) {
      await handle.writeFile('\n],"missingBaseline":' + JSON.stringify(missing) + '}\n');
      await handle.sync();
      await handle.close();
      // Do not replace a concurrently created report, including on an
      // external volume where hard links may not be supported.
      await copyFile(partial, file, constants.COPYFILE_EXCL);
      await unlink(partial);
    },
    close: () => handle.close(),
  };
}

function check(report) {
  if (report?.schema !== 1 || report.coordinates !== 'first-visible' || !Array.isArray(report.files))
    throw Error('이전 레이아웃 보고서 형식을 확인하세요.');
}

export async function indexBaseline(file) {
  const index = new Map();
  const input = createReadStream(file);
  const lines = createInterface({ input, crlfDelay: Infinity });
  let offset = 0,
    complete = false,
    fallback = false;
  const invalid = () => Error('이전 레이아웃 보고서가 불완전하거나 변경되었습니다.');
  let needRecord = false;
  try {
    for await (const line of lines) {
      if (!offset) {
        if (!line.endsWith(',"files":[')) {
          fallback = true;
          break;
        }
        check(JSON.parse(line + ']}'));
      } else if (complete) throw invalid();
      else if (line.startsWith('],"missingBaseline":')) {
        if (needRecord) throw invalid();
        complete = Array.isArray(JSON.parse('{"files":[' + line).missingBaseline);
      } else if (line) {
        if (index.size && !needRecord) throw invalid();
        needRecord = line.endsWith(',');
        const data = needRecord ? line.slice(0, -1) : line;
        const key = baselineKey(JSON.parse(data));
        index.set(key, { start: offset, end: offset + Buffer.byteLength(data) - 1 });
      }
      offset += Buffer.byteLength(line) + 1;
    }
  } finally {
    input.destroy();
  }
  if (fallback) {
    // Earlier versions used indented JSON, without source-line boundaries.
    const previous = JSON.parse(await readFile(file, 'utf8'));
    check(previous);
    const records = new Map(previous.files.map((f) => [baselineKey(f), f]));
    return { keys: records.keys(), lookup: async (key) => records.get(key) };
  }
  if (!complete) throw invalid();
  return {
    keys: index.keys(),
    async lookup(key) {
      const range = index.get(key);
      if (!range) return;
      const chunks = [];
      for await (const chunk of createReadStream(file, range)) chunks.push(chunk);
      const record = JSON.parse(Buffer.concat(chunks).toString('utf8'));
      if (baselineKey(record) !== key) throw invalid();
      return record;
    },
  };
}
