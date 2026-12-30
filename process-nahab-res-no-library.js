'use strict';

const fs = require('fs');
const path = require('path');
const { once } = require('events');

/*
 * ورودی اول: پوشه فایل‌های RES
 * ورودی دوم: مسیر فایل CSV خروجی
 */
const INPUT_DIR =
  process.argv[2] ||
  path.join(process.cwd(), '..');

const OUTPUT_CSV =
  process.argv[3] ||
  path.join(
    process.cwd(),
    'dead_persons.csv',
  );

const COLUMNS = [
  'ReferenceId',
  'NationalCode',
  'FirstName',
  'LastName',
  'BirthDate',
  'IssueNumber',
  'Status',
  'ErrorCode',
  'ErrorDescription',
  'SourceFolder',
  'SourceFile',
  'SourcePath',
];

/*
 * موقعیت ستون NationalCode
 */
const NATIONAL_CODE_COLUMN_INDEX =
  COLUMNS.indexOf('NationalCode');

function naturalCompare(left, right) {
  return left.localeCompare(
    right,
    undefined,
    {
      numeric: true,
      sensitivity: 'base',
    },
  );
}

/*
 * پیدا کردن تمام فایل‌های RES داخل پوشه‌ها
 */
function listResFiles(directory) {
  const resolvedDirectory =
    path.resolve(directory);

  if (!fs.existsSync(resolvedDirectory)) {
    throw new Error(
      `Input directory not found: ${resolvedDirectory}`,
    );
  }

  if (
    !fs
      .statSync(resolvedDirectory)
      .isDirectory()
  ) {
    throw new Error(
      `Input path is not a directory: ${resolvedDirectory}`,
    );
  }

  const files = [];

  function walk(currentDirectory) {
    const entries =
      fs.readdirSync(
        currentDirectory,
        {
          withFileTypes: true,
        },
      );

    entries.sort(
      (left, right) =>
        naturalCompare(
          left.name,
          right.name,
        ),
    );

    for (const entry of entries) {
      const fullPath =
        path.join(
          currentDirectory,
          entry.name,
        );

      if (entry.isDirectory()) {
        walk(fullPath);
        continue;
      }

      if (
        entry.isFile() &&
        entry.name
          .toLowerCase()
          .endsWith('.res')
      ) {
        files.push(fullPath);
      }
    }
  }

  walk(resolvedDirectory);

  return files.sort(naturalCompare);
}

/*
 * تشخیص Encoding فایل
 */
function detectEncoding(filePath) {
  const fileDescriptor =
    fs.openSync(filePath, 'r');

  try {
    const bytes = Buffer.alloc(3);

    const bytesRead =
      fs.readSync(
        fileDescriptor,
        bytes,
        0,
        3,
        0,
      );

    if (
      bytesRead >= 2 &&
      bytes[0] === 0xff &&
      bytes[1] === 0xfe
    ) {
      return 'utf16le';
    }

    if (
      bytesRead >= 2 &&
      bytes[0] === 0xfe &&
      bytes[1] === 0xff
    ) {
      throw new Error(
        `UTF-16BE is not supported: ${filePath}`,
      );
    }

    return 'utf8';
  } finally {
    fs.closeSync(fileDescriptor);
  }
}

/*
 * تبدیل XML Entityها
 */
function decodeXmlEntities(value) {
  return String(value)
    .replace(
      /<!\[CDATA\[([\s\S]*?)\]\]>/g,
      '$1',
    )
    .replace(
      /&#x([0-9a-f]+);/gi,
      (_, hex) =>
        String.fromCodePoint(
          parseInt(hex, 16),
        ),
    )
    .replace(
      /&#([0-9]+);/g,
      (_, decimal) =>
        String.fromCodePoint(
          parseInt(decimal, 10),
        ),
    )
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/&quot;/gi, '"')
    .replace(/&apos;/gi, "'")
    .replace(/&amp;/gi, '&')
    .replace(/<[^>]+>/g, '')
    .trim();
}

/*
 * استخراج مقدار یک Tag از XML
 */
function extractTag(xml, tagName) {
  if (!xml) {
    return '';
  }

  const prefix =
    '(?:[A-Za-z_][\\w.-]*:)?';

  const regex =
    new RegExp(
      `<${prefix}${tagName}\\b[^>]*>` +
        `([\\s\\S]*?)` +
        `<\\/${prefix}${tagName}\\s*>`,
      'i',
    );

  const match = regex.exec(xml);

  return match
    ? decodeXmlEntities(match[1])
    : '';
}

/*
 * استخراج کامل یک Tag
 */
function extractRawTag(xml, tagName) {
  if (!xml) {
    return '';
  }

  const prefix =
    '(?:[A-Za-z_][\\w.-]*:)?';

  const regex =
    new RegExp(
      `<${prefix}${tagName}\\b[^>]*>` +
        `[\\s\\S]*?` +
        `<\\/${prefix}${tagName}\\s*>`,
      'i',
    );

  const match = regex.exec(xml);

  return match ? match[0] : '';
}

function getSourceFolder(filePath) {
  const relativePath =
    path.relative(
      path.resolve(INPUT_DIR),
      filePath,
    );

  const parts =
    relativePath.split(path.sep);

  if (parts.length > 1) {
    return parts[0];
  }

  return path.basename(
    path.dirname(filePath),
  );
}

/*
 * بررسی PersonResponse
 *
 * فقط افرادی وارد خروجی می‌شوند که:
 * Status = INVALID
 * ErrorCode = 206
 * ErrorDescription = person is dead
 */
function parsePersonResponse(
  block,
  filePath,
) {
  const personBlock =
    extractRawTag(block, 'Person');

  const responseBlock =
    personBlock
      ? block.replace(personBlock, '')
      : block;

  const status =
    extractTag(
      responseBlock,
      'Status',
    );

  const errorCode =
    extractTag(
      responseBlock,
      'ErrorCode',
    );

  const errorDescription =
    extractTag(
      responseBlock,
      'ErrorDescription',
    );

  const isDead =
    status.trim().toUpperCase() ===
      'INVALID' &&
    errorCode.trim() === '206' &&
    errorDescription
      .trim()
      .toLowerCase() ===
      'person is dead';

  if (!isDead) {
    return null;
  }

  return {
    ReferenceId:
      extractTag(
        responseBlock,
        'ReferenceId',
      ),

    NationalCode:
      extractTag(
        personBlock,
        'NationalCode',
      ),

    FirstName:
      extractTag(
        personBlock,
        'FirstName',
      ),

    LastName:
      extractTag(
        personBlock,
        'LastName',
      ),

    BirthDate:
      extractTag(
        personBlock,
        'BirthDate',
      ),

    IssueNumber:
      extractTag(
        personBlock,
        'IssueNumber',
      ),

    Status: status,
    ErrorCode: errorCode,
    ErrorDescription:
      errorDescription,

    SourceFolder:
      getSourceFolder(filePath),

    SourceFile:
      path.basename(filePath),

    SourcePath:
      filePath,
  };
}

/*
 * آماده‌سازی سلول معمولی CSV
 */
function csvCell(value) {
  let text =
    value === null ||
    value === undefined
      ? ''
      : String(value);

  /*
   * جلوگیری از اجرای فرمول ناخواسته
   */
  if (/^[=+\-@]/.test(text)) {
    text = `'${text}`;
  }

  return `"${text.replace(/"/g, '""')}"`;
}

/*
 * ذخیره NationalCode به‌صورت Text
 *
 * مثلاً:
 * 0012345678
 *
 * در CSV به‌شکل زیر نوشته می‌شود:
 * ="0012345678"
 *
 * Excel آن را با صفر اول نمایش می‌دهد.
 */
function nationalCodeCsvCell(value) {
  const text =
    value === null ||
    value === undefined
      ? ''
      : String(value).trim();

  if (text === '') {
    return '""';
  }

  const excelTextValue =
    `="${text}"`;

  return (
    `"${excelTextValue.replace(
      /"/g,
      '""',
    )}"`
  );
}

async function writeCsvLine(
  stream,
  values,
  nationalCodeIndex = -1,
) {
  const line =
    values
      .map(
        (value, index) =>
          index === nationalCodeIndex
            ? nationalCodeCsvCell(value)
            : csvCell(value),
      )
      .join(',') +
    '\r\n';

  if (!stream.write(line, 'utf8')) {
    await once(stream, 'drain');
  }
}

/*
 * پردازش هر فایل RES به‌صورت Stream
 */
async function processResFile(
  filePath,
  onDeadPerson,
) {
  const encoding =
    detectEncoding(filePath);

  const input =
    fs.createReadStream(
      filePath,
      {
        encoding,
      },
    );

  let buffer = '';
  let responseCount = 0;
  let deadCount = 0;

  const startRegex =
    /<(?:[A-Za-z_][\w.-]*:)?PersonResponse\b[^>]*>/i;

  const endRegex =
    /<\/(?:[A-Za-z_][\w.-]*:)?PersonResponse\s*>/i;

  async function consumeBuffer(isFinal) {
    while (true) {
      const start =
        startRegex.exec(buffer);

      if (!start) {
        if (
          !isFinal &&
          buffer.length > 4096
        ) {
          buffer =
            buffer.slice(-4096);
        }

        return;
      }

      if (start.index > 0) {
        buffer =
          buffer.slice(start.index);
      }

      const end =
        endRegex.exec(buffer);

      if (!end) {
        return;
      }

      const endIndex =
        end.index +
        end[0].length;

      const responseBlock =
        buffer.slice(0, endIndex);

      buffer =
        buffer.slice(endIndex);

      responseCount += 1;

      const row =
        parsePersonResponse(
          responseBlock,
          filePath,
        );

      if (row) {
        await onDeadPerson(row);
        deadCount += 1;
      }
    }
  }

  for await (const chunk of input) {
    buffer += chunk;
    await consumeBuffer(false);
  }

  await consumeBuffer(true);

  if (
    startRegex.test(buffer) &&
    !endRegex.test(buffer)
  ) {
    throw new Error(
      'The file ends with an incomplete PersonResponse element.',
    );
  }

  return {
    responseCount,
    deadCount,
  };
}

async function main() {
  const files =
    listResFiles(INPUT_DIR);

  if (files.length === 0) {
    throw new Error(
      `No .res files found inside: ${path.resolve(
        INPUT_DIR,
      )}`,
    );
  }

  fs.mkdirSync(
    path.dirname(
      path.resolve(OUTPUT_CSV),
    ),
    {
      recursive: true,
    },
  );

  const output =
    fs.createWriteStream(
      OUTPUT_CSV,
      {
        encoding: 'utf8',
        flags: 'w',
      },
    );

  /*
   * UTF-8 BOM برای نمایش درست فارسی در Excel
   */
  output.write('\uFEFF');

  /*
   * نوشتن Header
   */
  await writeCsvLine(
    output,
    COLUMNS,
  );

  let responseCount = 0;
  let deadCount = 0;
  let failedCount = 0;

  const folderStats =
    new Map();

  const failedFiles = [];

  for (
    let index = 0;
    index < files.length;
    index += 1
  ) {
    const filePath = files[index];

    const folder =
      getSourceFolder(filePath);

    const stats =
      folderStats.get(folder) ||
      {
        files: 0,
        responses: 0,
        dead: 0,
        failed: 0,
      };

    stats.files += 1;

    folderStats.set(
      folder,
      stats,
    );

    console.log(
      `[${index + 1}/${files.length}] ` +
        `${folder} -> ` +
        `${path.basename(filePath)}`,
    );

    try {
      const result =
        await processResFile(
          filePath,
          async (row) => {
            await writeCsvLine(
              output,
              COLUMNS.map(
                (column) =>
                  row[column],
              ),

              /*
               * ستون NationalCode به‌صورت Text نوشته می‌شود.
               */
              NATIONAL_CODE_COLUMN_INDEX,
            );
          },
        );

      responseCount +=
        result.responseCount;

      deadCount +=
        result.deadCount;

      stats.responses +=
        result.responseCount;

      stats.dead +=
        result.deadCount;
    } catch (error) {
      failedCount += 1;
      stats.failed += 1;

      failedFiles.push({
        filePath,
        message: error.message,
      });

      console.error(
        `  Failed: ${error.message}`,
      );
    }
  }

  output.end();

  await once(output, 'finish');

  console.log(
    '\nPer-folder summary:',
  );

  const sortedFolderStats =
    [...folderStats.entries()]
      .sort(
        (left, right) =>
          naturalCompare(
            left[0],
            right[0],
          ),
      );

  for (
    const [
      folder,
      stats,
    ] of sortedFolderStats
  ) {
    console.log(
      `  ${folder}: ` +
        `files=${stats.files}, ` +
        `responses=${stats.responses}, ` +
        `dead=${stats.dead}, ` +
        `failed=${stats.failed}`,
    );
  }

  console.log('');
  console.log('Done.');

  console.log(
    `RES files: ${files.length}`,
  );

  console.log(
    `PersonResponse records: ${responseCount}`,
  );

  console.log(
    `Dead persons: ${deadCount}`,
  );

  console.log(
    `Failed files: ${failedCount}`,
  );

  console.log(
    `Output: ${path.resolve(
      OUTPUT_CSV,
    )}`,
  );

  if (failedFiles.length > 0) {
    console.log(
      '\nFailed file list:',
    );

    for (const failure of failedFiles) {
      console.log(
        `  ${failure.filePath} -> ${failure.message}`,
      );
    }

    process.exitCode = 2;
  }
}

main().catch(
  (error) => {
    console.error(
      '\nProgram failed:',
    );

    console.error(error.message);

    process.exitCode = 1;
  },
);