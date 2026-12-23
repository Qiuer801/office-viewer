import officeCrypto from 'officecrypto-tool';

/**
 * Detects password-protected Office containers. The underlying check inspects
 * the compound file structure, so plain legacy files (which are also OLE
 * containers) are not misclassified as encrypted.
 */
export function isEncryptedOfficeFile(buffer: Buffer): boolean {
  try {
    return officeCrypto.isEncrypted(buffer);
  } catch {
    // Too small or malformed; let the regular parser report the real error.
    return false;
  }
}

export async function decryptOfficeFile(buffer: Buffer, password: string): Promise<Buffer> {
  return officeCrypto.decrypt(buffer, { password });
}
