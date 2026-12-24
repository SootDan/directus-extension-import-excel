import multer from "multer";
import { backendMessages } from "../shared/i18nApi.js"; // adjust the path if needed
import { readRows } from "../shared/sheetRows.js";
import { convertValue } from "../shared/convertValue.js";

function formatMessage(template, params) {
  return template.replace(/\{(\w+)\}/g, (_, key) => params[key] || "");
}

// Uses the language of the Directus UI, or of the browser if the UI did not send one.
// Falls back to another variant of the same language ("de" or "de-AT" -> "de-DE"), then English.
function getMessages(req) {
  const language = String(req.body?.language || req.headers["accept-language"] || "").split(/[,;]/)[0].trim();
  const base = language.split("-")[0].toLowerCase();
  const key =
    Object.keys(backendMessages).find((locale) => locale === language) ||
    Object.keys(backendMessages).find((locale) => locale.split("-")[0] === base) ||
    "en-US";
  return backendMessages[key];
}

// Describes an error in the language of the given messages.
// `error` is a list of Directus errors, a single error, or { messageKey, params, code }.
function describeError(error, messages, item = {}) {
  if (error?.messageKey) return formatMessage(messages[error.messageKey], error.params);

  const list = error?.map?.((e) => {
    const field = e.extensions?.field || e.path || messages.unknownField;
    const type = e.extensions?.type || "validation";
    const code = e.code || "UNKNOWN_ERROR";
    const value = item[field];
    const detail = formatMessage(messages.fieldError, { field, type, code });
    return value === undefined ? detail : `${detail} | ${formatMessage(messages.fieldValue, { value: String(value) })}`;
  });

  return list?.join("; ") || error?.message || error || messages.unknownError;
}

// Logs in English and reports the error in the language of the user.
function handleItemError(row, error, logger, errors, messages, item) {
  const code =
    error?.errors?.[0]?.code || error?.[0]?.code || error?.code || "UNKNOWN";
  const logDetail = describeError(error, backendMessages["en-US"], item);

  logger.error(`Error in row ${row}: ${logDetail}`);
  logger.error({ row, error: logDetail, code });

  errors.push({ row, error: describeError(error, messages, item), code });
}


export default function registerEndpoint(router, { services, getSchema, logger }) {
  const { ItemsService } = services;

  const storage = multer.memoryStorage();
  const upload = multer({ storage });

  router.post("/", upload.single("file"), async (req, res) => {
    try {
      const messages = getMessages(req);

      if (!req.file)
        return res.status(400).json({ message: messages.missingFile });

      if (!req.body.collection)
        return res.status(400).json({ message: messages.missingCollection });

      if (!req.body.mapping)
        return res.status(400).json({ message: messages.missingMapping });

      // Excel row number of the header (1-based). 0 or missing: no header.
      const headerRow = Number(req.body.headerRow || 0);
      if (!Number.isSafeInteger(headerRow) || headerRow < 0)
        return res.status(400).json({ message: messages.invalidHeaderRow });

      const schema = await getSchema();
      const collectionName = req.body.collection;
      const mapping = JSON.parse(req.body.mapping);
      const caseModes = JSON.parse(req.body.caseModes || "{}"); // column index -> case mode
      const keyField = req.body.keyField || null;
      const fields = schema.collections[collectionName]?.fields ?? {};
      const errors = [];

      const itemsService = new ItemsService(collectionName, {
        schema,
        accountability: req.accountability,
      });

      const rows = readRows(req.file.buffer, "buffer");

      if (rows.length === 0)
        return res.status(400).json({ message: messages.emptyFile });

      const items = rows
        .map((row, rowIndex) => {
          const item = {};
          if (rowIndex < headerRow) return item; // skip the header and everything above it
          for (const [colIndex, fieldName] of Object.entries(mapping)) {
            if (fieldName) {
              const value = convertValue(row[colIndex], {
                caseMode: caseModes[colIndex],
                fieldType: fields[fieldName]?.type,
              });
              if (value === null) {
                const params = { field: fieldName, value: String(row[colIndex]) };
                handleItemError(rowIndex + 1, { messageKey: "invalidDate", params, code: "INVALID_DATE" }, logger, errors, messages);
                return {};
              }
              if (value !== "") item[fieldName] = value;
            }
          }
          item.__rowIndex = rowIndex + 1;
          return item;
        })
        .filter((item) => Object.keys(item).length > 1);

      if (items.length === 0 && errors.length === 0)
        return res.status(400).json({ message: messages.noValidItems });

      const results = [];
      let createdCount = 0;
      let updatedCount = 0;

      if (keyField) {
        const missingKey = items.find((item) => !(keyField in item));
        if (missingKey)
          return res.status(400).json({
            message: formatMessage(messages.missingKeyForUpsert, { keyField }),
          });

        const keyValues = [...new Set(items.map((item) => item[keyField]))];
        const existingItems = await itemsService.readByQuery({
          filter: { [keyField]: { _in: keyValues } },
          limit: keyValues.length,
        });

        const existingMap = new Map(
          existingItems.map((item) => [item[keyField], item])
        );

        for (const item of items) {
          const row = item.__rowIndex;
          const keyValue = item[keyField];

          try {
            if (existingMap.has(keyValue)) {
              const existing = existingMap.get(keyValue);
              await itemsService.updateOne(existing.id, item);
              results.push({ id: existing.id, action: "updated", row });
              updatedCount++;
            } else {
              const newId = await itemsService.createOne(item);
              results.push({ id: newId, action: "created", row });
              createdCount++;
            }
          } catch (error) {
            handleItemError(row, error, logger, errors, messages, item);
          }
        }
      } else {
        for (const item of items) {
          const row = item.__rowIndex;
          try {
            const newId = await itemsService.createOne(item);
            results.push({ id: newId, action: "created", row });
            createdCount++;
          } catch (error) {
            handleItemError(row, error, logger, errors, messages, item);
          }
        }
      }

      logger.info(
        `Import finished: ${createdCount} created, ${updatedCount} updated, ${errors.length} errors.`
      );
      logger.info({ created: createdCount, updated: updatedCount, failed: errors });

      const parts = [];
      if (createdCount > 0) parts.push(`${createdCount} ${messages.created}`);
      if (updatedCount > 0) parts.push(`${updatedCount} ${messages.updated}`);
      if (errors.length > 0)  parts.push(`${errors.length} ${messages.failed}`);

      const summary = parts.length > 0 ? parts.join(', ') : messages.none;

      return res.status(errors.length > 0 ? 207 : 200).json({
        message: `${results.length + errors.length} ${messages.processedItemsPrefix} ${summary}.`,
        created: createdCount,
        updated: updatedCount,
        failed: errors,
      });
    } catch (error) {
      const messages = getMessages(req);

      const code = error?.[0]?.code || error?.code || "UNKNOWN";

      const logDetail = describeError(error, backendMessages["en-US"]);

      logger.error(`Unexpected error: ${logDetail}`);
      logger.error({ code, error: logDetail });

      return res.status(error.statusCode || 500).json({
        message: formatMessage(messages.internalError, { error: describeError(error, messages) }),
        code,
      });
    }
  });
}
