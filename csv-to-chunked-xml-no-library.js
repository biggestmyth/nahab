'use strict';

const fs = require('fs');
const path = require('path');
const { once } = require('events');

/*
 * Command line arguments:
 *
 * process.argv[2] = CSV file path
 * process.argv[3] = output directory path
 */
const CSV_FILE =
  process.argv[2] ||
  path.join(process.cwd(), 'nahab_death1007.csv');

const OUTPUT_DIR =
  process.argv[3] ||
  path.join(process.cwd(), 'req_output');

/*
 * Maximum number of records in each output file
 */
const CHUNK_SIZE = 100_000;

/*
 * Reference ID settings
 *
 * Example:
 * NHFSABC1405050800000001
 * NHFSABC1405050800000002
 */
const REFERENCE_PREFIX = 'NHFSABC14050719';
const REFERENCE_COUNTER_LENGTH = 8;

/*
 * Output file name settings
 *
 * Example:
 * 20260730samanL2001.bat.rp.req
 * 20260730samanL2002.bat.rp.req
 */
const FILE_DATE = '20261011';
const FILE_NAME_PREFIX = 'samanL';
const START_FILE_NUMBER = 2001;

/*
 * XML header information
 */
const BIC = 'SABCIRTHXXX';

/*
 * Required CSV columns
 */
const REQUIRED_COLUMNS = [
  'FIRST_NAME',
  'LAST_NAME',
  'NATIONAL_ID',
  'CIVIL_ID_CERT_NO',
  'BIRTH_DATE',
];

/*
 * Limits the number of skipped-record warnings
 * printed to the console.
 *
 * This prevents the program from becoming slow
 * when there are many invalid records.
 */
const MAX_SKIP_WARNINGS = 100;

/**
 * Escape special XML characters.
 */
function xmlEscape(value) {
  return String(value)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

/**
 * Create the reference ID for a valid record.
 */
function createReferenceId(counter) {
  return (
    REFERENCE_PREFIX +
    String(counter).padStart(
      REFERENCE_COUNTER_LENGTH,
      '0',
    )
  );
}

/**
 * Create the output file name.
 */
function createOutputFileName(fileIndex) {
  const fileNumber =
    START_FILE_NUMBER + fileIndex - 1;

  return (
    FILE_DATE +
    FILE_NAME_PREFIX +
    String(fileNumber).padStart(4, '0') +
    '.bat.rp.req'
  );
}

/**
 * Create one XML person element.
 */
function createPersonXml(row, referenceId) {
  return (
    `    <person ` +
    `birth-date="${xmlEscape(row.BIRTH_DATE)}" ` +
    `issue-number="${xmlEscape(row.CIVIL_ID_CERT_NO)}" ` +
    `last-name="${xmlEscape(row.LAST_NAME)}" ` +
    `name="${xmlEscape(row.FIRST_NAME)}" ` +
    `national-code="${xmlEscape(row.NATIONAL_ID)}" ` +
    `reference-id="${xmlEscape(referenceId)}"` +
    `/>\n`
  );
}

/**
 * Write data to a stream and handle backpressure.
 */
async function writeWithBackpressure(
  stream,
  text,
) {
  if (!stream.write(text)) {
    await once(stream, 'drain');
  }
}

/**
 * Write one request file.
 */
async function writeReqFile(
  personLines,
  fileIndex,
) {
  const outputFileName =
    createOutputFileName(fileIndex);

  const outputPath = path.join(
    OUTPUT_DIR,
    outputFileName,
  );

  const outputStream =
    fs.createWriteStream(outputPath, {
      encoding: 'utf8',
      flags: 'w',
    });

  try {
    await writeWithBackpressure(
      outputStream,
      '<?xml version="1.0" encoding="UTF-8"?>\n',
    );

    await writeWithBackpressure(
      outputStream,
      '<individual-activity-level>\n',
    );

    await writeWithBackpressure(
      outputStream,
      '  <header>\n',
    );

    await writeWithBackpressure(
      outputStream,
      `    <bic>${BIC}</bic>\n`,
    );

    await writeWithBackpressure(
      outputStream,
      `    <record-count>${personLines.length}</record-count>\n`,
    );

    await writeWithBackpressure(
      outputStream,
      '  </header>\n',
    );

    await writeWithBackpressure(
      outputStream,
      '  <persons>\n',
    );

    /*
     * Records are written in the same order
     * in which they were read from the CSV.
     */
    for (const personLine of personLines) {
      await writeWithBackpressure(
        outputStream,
        personLine,
      );
    }

    await writeWithBackpressure(
      outputStream,
      '  </persons>\n',
    );

    await writeWithBackpressure(
      outputStream,
      '</individual-activity-level>\n',
    );

    outputStream.end();

    await once(
      outputStream,
      'finish',
    );
  } catch (error) {
    outputStream.destroy();

    /*
     * Remove an incomplete output file.
     */
    try {
      await fs.promises.unlink(outputPath);
    } catch {
      // The output file may not exist yet.
    }

    throw error;
  }

  console.log(
    `Written: ${outputFileName} | records=${personLines.length}`,
  );

  return outputPath;
}

/**
 * Normalise CSV header names.
 */
function normalizeHeaders(headers) {
  return headers.map(
    (header, index) => {
      let normalizedHeader =
        String(header ?? '').trim();

      /*
       * Remove the UTF-8 BOM from the first header.
       */
      if (index === 0) {
        normalizedHeader =
          normalizedHeader.replace(
            /^\uFEFF/,
            '',
          );
      }

      return normalizedHeader.toUpperCase();
    },
  );
}

/**
 * Convert an array of CSV values into an object.
 */
function rowToObject(headers, values) {
  const row = {};

  for (
    let index = 0;
    index < headers.length;
    index += 1
  ) {
    row[headers[index]] =
      values[index] ?? '';
  }

  return row;
}

/**
 * Clean values from required columns.
 */
function normalizeRow(row) {
  const normalized = {};

  for (const column of REQUIRED_COLUMNS) {
    normalized[column] =
      String(row[column] ?? '').trim();
  }

  return normalized;
}

/**
 * Find empty required columns.
 */
function findMissingColumns(row) {
  return REQUIRED_COLUMNS.filter(
    (column) => row[column] === '',
  );
}

/**
 * Check whether a complete CSV record is empty.
 */
function isEmptyRecord(values) {
  return values.every(
    (value) =>
      String(value ?? '').trim() === '',
  );
}

/**
 * CSV parser without external libraries.
 *
 * Supports:
 * - commas inside quoted fields
 * - new lines inside quoted fields
 * - escaped quotes using ""
 * - Windows CRLF line endings
 * - Linux LF line endings
 * - UTF-8 BOM
 */
async function* readCsvRecords(filePath) {
  const inputStream =
    fs.createReadStream(filePath, {
      encoding: 'utf8',
    });

  let record = [];
  let field = '';

  let inQuotes = false;
  let quotePending = false;
  let skipNextLf = false;
  let firstCharacter = true;

  function finishField() {
    record.push(field);
    field = '';
  }

  function finishRecord() {
    finishField();

    const completedRecord = record;

    record = [];

    return completedRecord;
  }

  for await (
    const chunk of inputStream
  ) {
    for (
      let index = 0;
      index < chunk.length;
      index += 1
    ) {
      const character = chunk[index];

      /*
       * Remove BOM from the beginning of the file.
       */
      if (firstCharacter) {
        firstCharacter = false;

        if (character === '\uFEFF') {
          continue;
        }
      }

      /*
       * Ignore LF after CR in a Windows CRLF line ending.
       */
      if (skipNextLf) {
        skipNextLf = false;

        if (character === '\n') {
          continue;
        }
      }

      /*
       * Handle a quoted CSV field.
       */
      if (inQuotes) {
        if (quotePending) {
          if (character === '"') {
            /*
             * Two quotes represent one real quote.
             */
            field += '"';
            quotePending = false;
            continue;
          }

          /*
           * The previous quote closed the quoted field.
           * Process the current character normally.
           */
          inQuotes = false;
          quotePending = false;
        } else if (character === '"') {
          quotePending = true;
          continue;
        } else {
          field += character;
          continue;
        }
      }

      /*
       * CSV column separator.
       */
      if (character === ',') {
        finishField();
        continue;
      }

      /*
       * Linux line ending.
       */
      if (character === '\n') {
        yield finishRecord();
        continue;
      }

      /*
       * Windows line ending.
       */
      if (character === '\r') {
        yield finishRecord();
        skipNextLf = true;
        continue;
      }

      /*
       * Start of a quoted field.
       */
      if (
        character === '"' &&
        field.length === 0
      ) {
        inQuotes = true;
        continue;
      }

      field += character;
    }
  }

  /*
   * The file ended immediately after a closing quote.
   */
  if (quotePending) {
    inQuotes = false;
    quotePending = false;
  }

  /*
   * The file contains an unclosed quoted field.
   */
  if (inQuotes) {
    throw new Error(
      'CSV contains an unclosed quoted field.',
    );
  }

  /*
   * Return the final record when the file
   * does not end with a new line.
   */
  if (
    field.length > 0 ||
    record.length > 0
  ) {
    yield finishRecord();
  }
}

/**
 * Escape text before using it in a RegExp.
 */
function escapeRegExp(value) {
  return String(value).replace(
    /[.*+?^${}()|[\]\\]/g,
    '\\$&',
  );
}

/**
 * Remove old output files created by this program.
 */
async function cleanOldOutputFiles() {
  await fs.promises.mkdir(
    OUTPUT_DIR,
    {
      recursive: true,
    },
  );

  const generatedFilePattern =
    new RegExp(
      `^${escapeRegExp(
        FILE_DATE + FILE_NAME_PREFIX,
      )}\\d+\\.bat\\.rp\\.req$`,
      'i',
    );

  const entries =
    await fs.promises.readdir(
      OUTPUT_DIR,
      {
        withFileTypes: true,
      },
    );

  let deletedCount = 0;

  for (const entry of entries) {
    if (
      entry.isFile() &&
      generatedFilePattern.test(entry.name)
    ) {
      await fs.promises.unlink(
        path.join(
          OUTPUT_DIR,
          entry.name,
        ),
      );

      deletedCount += 1;
    }
  }

  if (deletedCount > 0) {
    console.log(
      `Deleted old output files: ${deletedCount}`,
    );
  }
}

/**
 * Process the CSV file.
 */
async function processCsv() {
  if (!fs.existsSync(CSV_FILE)) {
    throw new Error(
      `CSV file not found: ${CSV_FILE}`,
    );
  }

  const inputStat =
    await fs.promises.stat(CSV_FILE);

  if (!inputStat.isFile()) {
    throw new Error(
      `Input path is not a file: ${CSV_FILE}`,
    );
  }

  /*
   * Remove output files from the previous execution.
   */
  await cleanOldOutputFiles();

  let headers = null;

  /*
   * CSV record number.
   * Record number 1 is the header.
   */
  let csvRecordNumber = 0;

  let chunkIndex = 1;
  let globalCounter = 1;
  let blankRecords = 0;

  /*
   * Counters for skipped records.
   */
  let skippedColumnCountRecords = 0;
  let skippedIncompleteRecords = 0;
  let displayedSkipWarnings = 0;

  let buffer = [];

  const createdFiles = [];

  /**
   * Print only a limited number of warnings.
   */
  function printSkipWarning(message) {
    if (
      displayedSkipWarnings <
      MAX_SKIP_WARNINGS
    ) {
      console.warn(message);

      displayedSkipWarnings += 1;

      return;
    }

    if (
      displayedSkipWarnings ===
      MAX_SKIP_WARNINGS
    ) {
      console.warn(
        `More skipped-record warnings were hidden after ${MAX_SKIP_WARNINGS} messages.`,
      );

      displayedSkipWarnings += 1;
    }
  }

  try {
    for await (
      const values of readCsvRecords(
        CSV_FILE,
      )
    ) {
      csvRecordNumber += 1;

      /*
       * The first CSV record contains the headers.
       */
      if (!headers) {
        headers =
          normalizeHeaders(values);

        const duplicateHeaders =
          headers.filter(
            (header, index) =>
              header !== '' &&
              headers.indexOf(header) !==
                index,
          );

        if (
          duplicateHeaders.length > 0
        ) {
          throw new Error(
            `Duplicate CSV headers: ${[
              ...new Set(
                duplicateHeaders,
              ),
            ].join(', ')}`,
          );
        }

        const missingHeaders =
          REQUIRED_COLUMNS.filter(
            (column) =>
              !headers.includes(column),
          );

        if (
          missingHeaders.length > 0
        ) {
          throw new Error(
            `Missing CSV columns: ${missingHeaders.join(', ')}`,
          );
        }

        console.log(
          `CSV headers validated: ${headers.join(', ')}`,
        );

        continue;
      }

      /*
       * Ignore a completely empty record.
       */
      if (isEmptyRecord(values)) {
        blankRecords += 1;
        continue;
      }

      /*
       * Skip records whose number of columns
       * is different from the header.
       */
      if (
        values.length !==
        headers.length
      ) {
        skippedColumnCountRecords += 1;

        printSkipWarning(
          `Skipped CSV record ${csvRecordNumber}: ` +
          `record has ${values.length} columns, ` +
          `but header has ${headers.length} columns.`,
        );

        continue;
      }

      const rawRow = rowToObject(
        headers,
        values,
      );

      const row =
        normalizeRow(rawRow);

      const missingColumns =
        findMissingColumns(row);

      /*
       * Skip incomplete records and continue
       * processing the remaining CSV records.
       */
      if (
        missingColumns.length > 0
      ) {
        skippedIncompleteRecords += 1;

        printSkipWarning(
          `Skipped CSV record ${csvRecordNumber}: ` +
          `missing values: ${missingColumns.join(', ')}`,
        );

        continue;
      }

      /*
       * Add a valid record in the same order
       * in which it appeared in the CSV.
       */
      buffer.push(
        createPersonXml(
          row,
          createReferenceId(
            globalCounter,
          ),
        ),
      );

      /*
       * The reference counter is increased
       * only for valid records.
       */
      globalCounter += 1;

      /*
       * Write the current file after reaching
       * the configured chunk size.
       */
      if (
        buffer.length >= CHUNK_SIZE
      ) {
        const outputPath =
          await writeReqFile(
            buffer,
            chunkIndex,
          );

        createdFiles.push(
          outputPath,
        );

        chunkIndex += 1;
        buffer = [];
      }
    }

    if (!headers) {
      throw new Error(
        'CSV file is empty or has no readable header.',
      );
    }

    /*
     * Write the remaining valid records.
     */
    if (buffer.length > 0) {
      const outputPath =
        await writeReqFile(
          buffer,
          chunkIndex,
        );

      createdFiles.push(
        outputPath,
      );
    }
  } catch (error) {
    /*
     * Remove files created during this execution
     * when an unexpected fatal error occurs.
     */
    for (const createdFile of createdFiles) {
      try {
        await fs.promises.unlink(
          createdFile,
        );
      } catch {
        // Ignore cleanup errors.
      }
    }

    throw error;
  }

  const validRecordCount =
    globalCounter - 1;

  const totalSkippedRecords =
    blankRecords +
    skippedColumnCountRecords +
    skippedIncompleteRecords;

  console.log('');
  console.log(
    'Conversion completed successfully.',
  );

  console.log(
    `CSV records read: ${csvRecordNumber}`,
  );

  console.log(
    `Valid records: ${validRecordCount}`,
  );

  console.log(
    `Blank records ignored: ${blankRecords}`,
  );

  console.log(
    `Records skipped because of column-count mismatch: ${skippedColumnCountRecords}`,
  );

  console.log(
    `Incomplete records skipped: ${skippedIncompleteRecords}`,
  );

  console.log(
    `Total skipped records: ${totalSkippedRecords}`,
  );

  console.log(
    `Output files: ${createdFiles.length}`,
  );

  console.log(
    `First reference ID: ${
      validRecordCount > 0
        ? createReferenceId(1)
        : '-'
    }`,
  );

  console.log(
    `Last reference ID: ${
      validRecordCount > 0
        ? createReferenceId(
            validRecordCount,
          )
        : '-'
    }`,
  );

  console.log(
    `Output directory: ${path.resolve(
      OUTPUT_DIR,
    )}`,
  );
}

processCsv().catch((error) => {
  console.error('');

  console.error(
    'Failed to convert CSV to request files:',
  );

  console.error(error.message);

  process.exitCode = 1;
});