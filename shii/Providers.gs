// Providers.gs
// AI provider calls (Gemini + OpenAI) using UrlFetchApp. Retry/backoff, model
// fallback, inline base64 for small PDFs, and file-upload for larger PDFs.
// Two-stage support: callInspection (stage 1, PDF) and callText (stage 2, text
// only). Uploaded files are always deleted, incl. error paths. API keys go in
// headers only and are NEVER logged.

var REAL_AI = REAL_AI || {};

REAL_AI.Providers = (function () {

  function getProvider(providerKey) {
    var cfg = REAL_AI.CONFIG.PROVIDERS[String(providerKey).toUpperCase()];
    if (!cfg) throw { message: 'Unknown provider: ' + providerKey };
    return cfg;
  }

  function replaceModel(endpoint, model) {
    return endpoint.split('{model}').join(model);
  }

  function isModelNotFound(err) {
    var m = String((err && err.message) || '');
    var h = Number((err && err.httpStatus) || 0);
    return h === 404 || /model.*(not found|deprecated|does not exist|is not supported)/i.test(m);
  }

  function backoffMs(attempt) {
    return REAL_AI.CONFIG.BASE_RETRY_MS * Math.pow(2, attempt);
  }

  function stripAdditionalProperties(node) {
    if (!node || typeof node !== 'object') return node;
    if (Array.isArray(node)) {
      for (var i = 0; i < node.length; i++) node[i] = stripAdditionalProperties(node[i]);
      return node;
    }
    delete node.additionalProperties;
    if (node.properties) {
      var keys = Object.keys(node.properties);
      for (var k = 0; k < keys.length; k++) node.properties[keys[k]] = stripAdditionalProperties(node.properties[keys[k]]);
    }
    if (node.items) node.items = stripAdditionalProperties(node.items);
    return node;
  }

  function fetchWithRetry(url, opts, provider) {
    var attempt = 0;
    while (true) {
      var resp;
      try {
        resp = UrlFetchApp.fetch(url, opts);
      } catch (e) {
        var mapped = REAL_AI.Errors.mapError(e, provider.key, { detail: String(e) });
        if (mapped.retryable && attempt < REAL_AI.CONFIG.MAX_RETRIES) {
          Utilities.sleep(backoffMs(attempt));
          attempt++;
          continue;
        }
        throw e;
      }
      var status = resp.getResponseCode();
      if (status >= 200 && status < 300) return resp;
      var body = resp.getContentText();
      var errObj = { httpStatus: status, message: body };
      var mapped2 = REAL_AI.Errors.mapError(errObj, provider.key, { detail: body });
      console.log('[http] ' + provider.key + ' status=' + status + ' body=' + REAL_AI.Errors.redactKeys(body).slice(0, 500));
      if (mapped2.retryable && attempt < REAL_AI.CONFIG.MAX_RETRIES) {
        Utilities.sleep(backoffMs(attempt));
        attempt++;
        continue;
      }
      throw errObj;
    }
  }

  // Stage 1: send the PDF and get the inspection JSON.
  function invokeModel(provider, model, blob, sizeBytes, promptObj, apiKey, useUpload, fileRef) {
    var schema = promptObj.schema;
    var url, opts, body;
    if (provider.key === 'GEMINI') {
      schema = stripAdditionalProperties(schema);
      url = replaceModel(provider.endpointGenerate, model);
      var parts = [{ text: promptObj.user }];
      if (useUpload) {
        parts.push({ fileData: { mimeType: 'application/pdf', fileUri: fileRef.fileUri } });
      } else {
        var b64 = Utilities.base64Encode(blob.getBytes());
        parts.push({ inlineData: { mimeType: 'application/pdf', data: b64 } });
      }
      body = {
        systemInstruction: { parts: [{ text: promptObj.system }] },
        contents: [{ role: 'user', parts: parts }],
        generationConfig: { responseMimeType: 'application/json', responseSchema: schema, temperature: 0.2 }
      };
      opts = { method: 'post', muteHttpExceptions: true, contentType: 'application/json', headers: {}, payload: JSON.stringify(body), timeoutSeconds: 240 };
      opts.headers[provider.keyHeader] = apiKey;
    } else {
      url = replaceModel(provider.endpointGenerate, model);
      var userContent = [];
      if (useUpload) {
        userContent.push({ type: 'file', file: { filename: 'inspection.pdf', file_id: fileRef.fileId } });
      } else {
        var b64o = Utilities.base64Encode(blob.getBytes());
        userContent.push({ type: 'file', file: { filename: 'inspection.pdf', file_data: 'data:application/pdf;base64,' + b64o } });
      }
      userContent.push({ type: 'text', text: promptObj.user });
      body = {
        model: model,
        messages: [{ role: 'system', content: promptObj.system }, { role: 'user', content: userContent }],
        response_format: { type: 'json_schema', json_schema: { name: 'inspection_report', strict: true, schema: schema } }
      };
      opts = { method: 'post', muteHttpExceptions: true, contentType: 'application/json', headers: { Authorization: provider.authPrefix + apiKey }, payload: JSON.stringify(body), timeoutSeconds: 240 };
    }
    console.log('[run] stage1 provider=' + provider.key + ' model=' + model + ' path=' + (useUpload ? 'upload' : 'inline'));
    var resp = REAL_AI.Log.timed('Stage 1 model', function () { return fetchWithRetry(url, opts, provider); });
    return parseResponse(resp.getContentText(), provider);
  }

  // Stage 2: text-only request (no PDF) for next steps + email.
  function callText(providerKey, promptObj, apiKey) {
    var provider = getProvider(providerKey);
    var models = [provider.primaryModel, provider.fallbackModel];
    var lastErr = null;
    for (var i = 0; i < models.length; i++) {
      try {
        console.log('[run] stage2 provider=' + provider.key + ' model=' + models[i]);
        return REAL_AI.Log.timed('Stage 2 model', function () {
          return buildTextAndFetch(provider, models[i], promptObj, apiKey);
        });
      } catch (e) {
        lastErr = e;
        if (!isModelNotFound(e)) throw e;
      }
    }
    throw lastErr;
  }

  function buildTextAndFetch(provider, model, promptObj, apiKey) {
    var schema = promptObj.schema;
    var url = replaceModel(provider.endpointGenerate, model);
    var body, opts;
    if (provider.key === 'GEMINI') {
      body = {
        systemInstruction: { parts: [{ text: promptObj.system }] },
        contents: [{ role: 'user', parts: [{ text: promptObj.user }] }],
        generationConfig: { responseMimeType: 'application/json', responseSchema: stripAdditionalProperties(schema), temperature: 0.2 }
      };
      opts = { method: 'post', muteHttpExceptions: true, contentType: 'application/json', headers: {}, payload: JSON.stringify(body), timeoutSeconds: 240 };
      opts.headers[provider.keyHeader] = apiKey;
    } else {
      body = {
        model: model,
        messages: [{ role: 'system', content: promptObj.system }, { role: 'user', content: promptObj.user }],
        response_format: { type: 'json_schema', json_schema: { name: 'email_and_steps', strict: true, schema: schema } }
      };
      opts = { method: 'post', muteHttpExceptions: true, contentType: 'application/json', headers: { Authorization: provider.authPrefix + apiKey }, payload: JSON.stringify(body), timeoutSeconds: 240 };
    }
    var resp = fetchWithRetry(url, opts, provider);
    return parseResponse(resp.getContentText(), provider);
  }

  function parseResponse(text, provider) {
    var data = JSON.parse(text);
    if (provider.key === 'GEMINI') {
      var part = data.candidates && data.candidates[0] && data.candidates[0].content && data.candidates[0].content.parts && data.candidates[0].content.parts[0];
      if (!part || !part.text) throw { message: 'Gemini returned no text.', httpStatus: 200 };
      return part.text;
    }
    var content = data.choices && data.choices[0] && data.choices[0].message && data.choices[0].message.content;
    if (typeof content !== 'string' || !content) throw { message: 'OpenAI returned no content.', httpStatus: 200 };
    return content;
  }

  // Public entry: stage 1. Upload once, run model (with fallback), always delete.
  function callInspection(providerKey, blob, sizeBytes, promptObj, apiKey) {
    var provider = getProvider(providerKey);
    var useUpload = provider.supportsFileUpload && sizeBytes > provider.maxInlineBytes;
    var fileRef = null;
    if (useUpload) {
      fileRef = provider.key === 'GEMINI'
        ? geminiUpload(provider, blob, sizeBytes, apiKey)
        : openAiUpload(provider, blob, sizeBytes, apiKey);
    }
    try {
      var models = [provider.primaryModel, provider.fallbackModel];
      var lastErr = null;
      for (var i = 0; i < models.length; i++) {
        try {
          return invokeModel(provider, models[i], blob, sizeBytes, promptObj, apiKey, useUpload, fileRef);
        } catch (e) {
          lastErr = e;
          if (!isModelNotFound(e)) throw e;
        }
      }
      throw lastErr;
    } finally {
      if (fileRef) {
        try { deleteUploadedFile(provider, apiKey, fileRef); }
        catch (cleanupErr) { /* cleanup must not mask the analysis result */ }
      }
    }
  }

  // --- Gemini file upload (resumable). Returns { fileUri, fileName }.
  function geminiUpload(provider, blob, sizeBytes, apiKey) {
    return REAL_AI.Log.timed('Stage 1 upload', function () {
      var startUrl = provider.uploadEndpoint;
      var startOpts = {
        method: 'post', muteHttpExceptions: true, contentType: 'application/json',
        headers: {
          'X-Goog-Upload-Protocol': 'resumable',
          'X-Goog-Upload-Command': 'start',
          'X-Goog-Upload-Header-Content-Length': String(sizeBytes),
          'X-Goog-Upload-Header-Content-Type': 'application/pdf'
        },
        payload: JSON.stringify({ file: { display_name: 'inspection.pdf' } })
      };
      startOpts.headers[provider.keyHeader] = apiKey;
      var start = fetchWithRetry(startUrl, startOpts, provider);
      var hdrs = start.getHeaders();
      var uploadUrl = hdrs['x-goog-upload-url'] || hdrs['X-Goog-Upload-URL'] || null;
      if (!uploadUrl) throw { message: 'Gemini upload did not return an upload URL.' };

      var upOpts = {
        method: 'post', muteHttpExceptions: true, contentType: 'application/pdf',
        headers: { 'X-Goog-Upload-Command': 'upload, finalize', 'X-Goog-Upload-Offset': '0', 'Content-Length': String(sizeBytes) },
        payload: blob.getBytes()
      };
      var up = fetchWithRetry(uploadUrl, upOpts, provider);
      var info = JSON.parse(up.getContentText());
      var fileUri = info.file && info.file.uri;
      var fileName = info.file && info.file.name;
      if (!fileUri) throw { message: 'Gemini upload completed but no file URI was returned.' };
      try {
        waitUntilActive(provider, apiKey, fileName);
      } catch (e) {
        try { deleteUploadedFile(provider, apiKey, { fileName: fileName }); } catch (x) { /* ignore */ }
        throw e;
      }
      return { fileUri: fileUri, fileName: fileName };
    });
  }

  function waitUntilActive(provider, apiKey, fileName) {
    REAL_AI.Log.timed('Stage 1 wait ACTIVE', function () {
      var attempts = 0;
      while (attempts < 10) {
        var url = 'https://generativelanguage.googleapis.com/v1beta/files/' + encodeURIComponent(fileName);
        var opts = { method: 'get', muteHttpExceptions: true, headers: {} };
        opts.headers[provider.keyHeader] = apiKey;
        var resp = fetchWithRetry(url, opts, provider);
        var info = JSON.parse(resp.getContentText());
        if (info.state === 'ACTIVE') return;
        if (info.state === 'FAILED') {
          try { deleteUploadedFile(provider, apiKey, { fileName: fileName }); } catch (x) { /* ignore */ }
          throw { message: 'Gemini could not process the uploaded PDF.' };
        }
        Utilities.sleep(2000);
        attempts++;
      }
      throw REAL_AI.Errors.localError('TIMEOUT', 'Gemini upload processing timed out.');
    });
  }

  // --- OpenAI file upload (multipart). Returns { fileId }.
  function openAiUpload(provider, blob, sizeBytes, apiKey) {
    return REAL_AI.Log.timed('Stage 1 upload', function () {
      var opts = { method: 'post', muteHttpExceptions: true, headers: { Authorization: provider.authPrefix + apiKey }, payload: { purpose: 'user_data', file: blob } };
      var resp = fetchWithRetry(provider.uploadEndpoint, opts, provider);
      var info = JSON.parse(resp.getContentText());
      if (!info.id) throw { message: 'OpenAI upload did not return a file id.' };
      return { fileId: info.id };
    });
  }

  // Delete an uploaded file; log success/failure WITHOUT the key.
  function deleteUploadedFile(provider, apiKey, fileRef) {
    if (!fileRef) return;
    var url, opts;
    if (provider.key === 'GEMINI') {
      url = 'https://generativelanguage.googleapis.com/v1beta/files/' + encodeURIComponent(fileRef.fileName);
      opts = { method: 'delete', muteHttpExceptions: true, headers: {} };
      opts.headers[provider.keyHeader] = apiKey;
    } else {
      url = provider.uploadEndpoint + '/' + encodeURIComponent(fileRef.fileId);
      opts = { method: 'delete', muteHttpExceptions: true, headers: { Authorization: provider.authPrefix + apiKey } };
    }
    var id = fileRef.fileId || fileRef.fileName;
    try {
      fetchWithRetry(url, opts, provider);
      console.log('[cleanup] deleted ' + provider.key + ' file ' + id);
    } catch (e) {
      console.log('[cleanup] delete FAILED provider=' + provider.key + ' id=' + id + ' err=' + REAL_AI.Errors.redactKeys(String((e && e.message) || e)));
      throw e;
    }
  }

  // Model availability check via the provider's list-models endpoint.
  function checkModels(providerKey, apiKey) {
    var provider = getProvider(providerKey);
    var configured = [provider.primaryModel, provider.fallbackModel];
    var opts;
    if (provider.key === 'GEMINI') {
      opts = { method: 'get', muteHttpExceptions: true, headers: {} };
      opts.headers[provider.keyHeader] = apiKey;
    } else {
      opts = { method: 'get', muteHttpExceptions: true, headers: { Authorization: provider.authPrefix + apiKey } };
    }
    var resp = REAL_AI.Log.timed('List models', function () { return fetchWithRetry(provider.listModelsEndpoint, opts, provider); });
    var data = JSON.parse(resp.getContentText());
    var available = [];
    if (provider.key === 'GEMINI') {
      (data.models || []).forEach(function (m) { available.push(String(m.name || '').replace(/^models\//, '')); });
    } else {
      (data.data || []).forEach(function (m) { available.push(String(m.id || '')); });
    }
    var present = [];
    var missing = [];
    configured.forEach(function (mm) { if (available.indexOf(mm) !== -1) present.push(mm); else missing.push(mm); });
    return { present: present, missing: missing };
  }

  function testConnection(providerKey, apiKey) {
    var provider = getProvider(providerKey);
    var text = callText(providerKey, {
      system: 'Reply with one word.',
      user: 'Say OK.',
      schema: { type: 'object', additionalProperties: false, properties: { ok: { type: 'boolean' } }, required: ['ok'] }
    }, apiKey);
    void text;
    return 'Key works';
  }

  // Multi-file stage 1: sends several normalized files (pdf/text) in one request.
  // Uses the same body shapes as the single-file path (multiple parts), the same
  // model fallback, and always cleans up any uploaded files. Text files are sent
  // as text parts; PDFs are sent inline (or as uploaded fileData/file_id when too
  // large for inline).
  function invokeModelFiles(provider, model, files, promptObj, apiKey) {
    var schema = promptObj.schema;
    var url = replaceModel(provider.endpointGenerate, model);
    var body, opts;
    if (provider.key === 'GEMINI') {
      schema = stripAdditionalProperties(schema);
      var parts = [{ text: promptObj.user }];
      files.forEach(function (f) {
        if (f.kind === 'text') { parts.push({ text: f.text }); }
        else if (f.fileRef) { parts.push({ fileData: { mimeType: 'application/pdf', fileUri: f.fileRef.fileUri } }); }
        else {
          var b64 = Utilities.base64Encode(f.blob.getBytes());
          parts.push({ inlineData: { mimeType: f.mime || 'application/pdf', data: b64 } });
        }
      });
      body = {
        systemInstruction: { parts: [{ text: promptObj.system }] },
        contents: [{ role: 'user', parts: parts }],
        generationConfig: { responseMimeType: 'application/json', responseSchema: schema, temperature: 0.2 }
      };
      opts = { method: 'post', muteHttpExceptions: true, contentType: 'application/json', headers: {}, payload: JSON.stringify(body), timeoutSeconds: 240 };
      opts.headers[provider.keyHeader] = apiKey;
    } else {
      var userContent = [{ type: 'text', text: promptObj.user }];
      files.forEach(function (f) {
        if (f.kind === 'text') { userContent.push({ type: 'text', text: f.text }); }
        else if (f.fileRef) { userContent.push({ type: 'file', file: { filename: f.name || 'document.pdf', file_id: f.fileRef.fileId } }); }
        else {
          var b64o = Utilities.base64Encode(f.blob.getBytes());
          userContent.push({ type: 'file', file: { filename: f.name || 'document.pdf', file_data: 'data:' + (f.mime || 'application/pdf') + ';base64,' + b64o } });
        }
      });
      body = {
        model: model,
        messages: [{ role: 'system', content: promptObj.system }, { role: 'user', content: userContent }],
        response_format: { type: 'json_schema', json_schema: { name: 'inspection_report', strict: true, schema: schema } }
      };
      opts = { method: 'post', muteHttpExceptions: true, contentType: 'application/json', headers: { Authorization: provider.authPrefix + apiKey }, payload: JSON.stringify(body), timeoutSeconds: 240 };
    }
    console.log('[run] stage1-multi provider=' + provider.key + ' model=' + model + ' files=' + files.length);
    var resp = REAL_AI.Log.timed('Stage 1 model', function () { return fetchWithRetry(url, opts, provider); });
    return parseResponse(resp.getContentText(), provider);
  }

  function callInspectionFiles(providerKey, files, promptObj, apiKey) {
    var provider = getProvider(providerKey);
    var items = (files || []).slice();
    var refs = [];
    try {
      items.forEach(function (f) {
        if (f.kind === 'pdf' && f.sizeBytes > provider.maxInlineBytes) {
          var ref = provider.key === 'GEMINI'
            ? geminiUpload(provider, f.blob, f.sizeBytes, apiKey)
            : openAiUpload(provider, f.blob, f.sizeBytes, apiKey);
          f.fileRef = ref;
          refs.push(ref);
        }
      });
      var models = [provider.primaryModel, provider.fallbackModel];
      var lastErr = null;
      for (var i = 0; i < models.length; i++) {
        try {
          return invokeModelFiles(provider, models[i], items, promptObj, apiKey);
        } catch (e) {
          lastErr = e;
          if (!isModelNotFound(e)) throw e;
        }
      }
      throw lastErr;
    } finally {
      refs.forEach(function (r) { try { deleteUploadedFile(provider, apiKey, r); } catch (e) {} });
    }
  }

  return {
    callInspection: callInspection,
    callInspectionFiles: callInspectionFiles,
    callText: callText,
    checkModels: checkModels,
    testConnection: testConnection
  };
})();