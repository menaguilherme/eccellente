/** Base class for all errors thrown by the public API. */
export class EccellenteError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'EccellenteError';
  }
}
