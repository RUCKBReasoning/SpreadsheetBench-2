// @requires: core
// @source: ecma-376:18.17.7.251, excel-fitted

/**
 * Excel PHONETIC(reference): the furigana stored with a cell's Japanese text. Google's
 * import drops furigana, and Excel returns #N/A for a cell without furigana (checked
 * against desktop Excel, 2026-10-29), so a converted sheet always gets #N/A.
 *
 * @param {any} reference
 * @return #N/A
 * @customfunction
 */
function PHONETIC(reference) {
  xlErr_("#N/A", "no furigana: Google's import drops it");
}
