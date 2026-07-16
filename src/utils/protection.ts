/**
 * Legacy 16-bit password hash for sheet/workbook protection (ECMA-376 legacy;
 * ported from openpyxl utils/protection.py). This deters casual edits only —
 * it is NOT encryption and is trivially brute-forceable.
 */
export function hashPassword(plaintext: string): string {
  let password = 0x0000;
  for (let i = 0; i < plaintext.length; i++) {
    let value = plaintext.charCodeAt(i) << (i + 1);
    const rotated = value >> 15;
    value &= 0x7fff;
    password ^= value | rotated;
  }
  password ^= plaintext.length;
  password ^= 0xce4b;
  return password.toString(16).toUpperCase();
}
