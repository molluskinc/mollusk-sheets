/*
 * Mollusk Geocoder for Excel: the custom functions MOLLUSK.GEOCODE and
 * MOLLUSK.REVERSE. They run in the shared runtime (the task pane's page), so
 * the key saved in the task pane and the answer cache are the same here.
 *
 * MIT License. Copyright (c) 2026 Mollusk, Inc.
 */
(function (root) {
  'use strict';
  var Core = root.MolluskCore;
  var Client = root.MolluskClient;
  var KEY_ITEM = 'mollusk_api_key';
  var cache = new Client.MemoryCache();

  function getKey() {
    return OfficeRuntime.storage.getItem(KEY_ITEM).then(function (k) { return k || ''; });
  }
  function setKey(key) {
    var problem = Core.validateKey(key);
    if (problem) return Promise.reject(new Error(problem));
    return OfficeRuntime.storage.setItem(KEY_ITEM, key.trim());
  }
  function clearKey() {
    return OfficeRuntime.storage.removeItem(KEY_ITEM);
  }

  function cfError(message, code) {
    // Excel shows at most 256 characters of a custom function's error message.
    return new CustomFunctions.Error(code || CustomFunctions.ErrorCode.notAvailable, String(message).slice(0, 255));
  }

  function newClient() {
    return getKey().then(function (key) {
      var problem = Core.validateKey(key);
      if (problem) throw new Error(problem.replace('Extensions > Mollusk Geocoder > Settings', 'the Mollusk Geocoder task pane'));
      return new Client.Client({ key: key, fetch: root.fetch.bind(root), cache: cache });
    });
  }

  var geocodeBatcher = new Client.Batcher(newClient, 'geocode');
  var reverseBatcher = new Client.Batcher(newClient, 'reverse');

  function fieldsOrThrow(spec, defaults) {
    try {
      return Core.parseFields(spec, defaults);
    } catch (e) {
      throw cfError(e.message, CustomFunctions.ErrorCode.invalidValue);
    }
  }

  function toRow(outcome, fields) {
    return outcome.answer ? Core.answerToRow(outcome.answer, fields) : Core.errorRow(outcome.text, fields);
  }

  /**
   * Geocodes a US address. Returns latitude and longitude by default.
   * @param {string} address
   * @param {string} [fields]
   * @returns {Promise<any[][]>}
   */
  function geocode(address, fields) {
    var f = fieldsOrThrow(fields, Core.DEFAULT_GEOCODE_FIELDS);
    if (Core.normalizeAddress(address) === '') return Promise.resolve([Core.errorRow('', f)]);
    return geocodeBatcher.add(address).then(function (o) { return [toRow(o, f)]; }, function (e) { throw cfError(e.message); });
  }

  /**
   * Finds the US address at a coordinate. Returns the address by default.
   * @param {number} lat
   * @param {number} lng
   * @param {string} [fields]
   * @returns {Promise<any[][]>}
   */
  function reverse(lat, lng, fields) {
    var f = fieldsOrThrow(fields, Core.DEFAULT_REVERSE_FIELDS);
    return reverseBatcher.add([lat, lng]).then(function (o) { return [toRow(o, f)]; }, function (e) { throw cfError(e.message); });
  }

  CustomFunctions.associate('GEOCODE', geocode);
  CustomFunctions.associate('REVERSE', reverse);

  // For the task pane, which runs in the same page.
  root.MolluskExcel = { getKey: getKey, setKey: setKey, clearKey: clearKey, newClient: newClient, cache: cache };
})(typeof window !== 'undefined' ? window : globalThis);
