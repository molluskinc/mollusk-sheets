/*
 * Mollusk Geocoder for Google Sheets: the custom functions.
 *
 * MIT License. Copyright (c) 2026 Mollusk, Inc.
 */

/**
 * Geocodes a US address (or a range of addresses) with Mollusk Geocoder.
 * Returns latitude and longitude in two cells by default. A row without a
 * point shows its match code (NO_MATCH, AMBIGUOUS, ...) in the first cell.
 *
 * @param {string|Array<Array<string>>} address One address on one line, or a range of them.
 * @param {string} [fields] Optional. Comma-separated: lat, lon, formatted, code, accuracy, confidence, county_fips, parcel_id, mollusk_parcel_id, notes, h3. Default "lat,lon".
 * @return One row of values for each address.
 * @customfunction
 */
function MOLLUSK_GEOCODE(address, fields) {
  var f = MolluskCore.parseFields(fields, MolluskCore.DEFAULT_GEOCODE_FIELDS);
  var input = MolluskCore.flattenInput(address);
  if (!input.isRange && MolluskCore.normalizeAddress(address) === '') return '';
  return runCustomFunction_('geocode', input.values, f);
}

/**
 * Finds the US address at a coordinate (or at each pair of a latitude and a
 * longitude range) with Mollusk Geocoder. Returns the address by default.
 *
 * @param {number|Array<Array<number>>} lat Latitude, or a range of latitudes.
 * @param {number|Array<Array<number>>} lng Longitude, or a range of longitudes of the same size.
 * @param {string} [fields] Optional. Comma-separated: formatted, code, accuracy, distance_m, lat, lon, county_fips, parcel_id, mollusk_parcel_id, notes, h3. Default "formatted".
 * @return One row of values for each coordinate.
 * @customfunction
 */
function MOLLUSK_REVERSE(lat, lng, fields) {
  var f = MolluskCore.parseFields(fields, MolluskCore.DEFAULT_REVERSE_FIELDS);
  var pairs = MolluskCore.pairCoordinates(lat, lng);
  if (!pairs.isRange && MolluskCore.normalizeAddress(lat) === '' && MolluskCore.normalizeAddress(lng) === '') return '';
  return runCustomFunction_('reverse', pairs.points, f);
}

function runCustomFunction_(kind, inputs, fields) {
  var key = getApiKey_();
  var problem = MolluskCore.validateKey(key);
  if (problem) throw new Error(problem);
  if (inputs.length > MolluskCore.MAX_BULK_ITEMS) {
    throw new Error('More than 1,000 cells: use Extensions > Mollusk Geocoder > Geocode a column.');
  }
  var res = answerInputs_(kind, inputs, key, MolluskCore.MAX_BULK_ITEMS);
  if (!res.ok) throw new Error(res.error.message);
  return outcomesToRows_(res.outcomes, fields);
}
