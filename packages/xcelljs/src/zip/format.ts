/** ZIP format constants (APPNOTE.TXT 6.3.10). */

export const SIG_LOCAL_FILE = 0x04034b50;
export const SIG_CENTRAL_DIR = 0x02014b50;
export const SIG_END_OF_CENTRAL_DIR = 0x06054b50;
export const SIG_ZIP64_END_OF_CENTRAL_DIR = 0x06064b50;
export const SIG_ZIP64_LOCATOR = 0x07064b50;
export const SIG_DATA_DESCRIPTOR = 0x08074b50;

export const LOCAL_HEADER_SIZE = 30;
export const CENTRAL_HEADER_SIZE = 46;
export const EOCD_SIZE = 22;
export const ZIP64_EOCD_SIZE = 56;
export const ZIP64_LOCATOR_SIZE = 20;
export const MAX_COMMENT_SIZE = 0xffff;

export const ZIP64_EXTRA_ID = 0x0001;
export const U16_MAX = 0xffff;
export const U32_MAX = 0xffffffff;

export const FLAG_ENCRYPTED = 1 << 0;
export const FLAG_DATA_DESCRIPTOR = 1 << 3;
export const FLAG_UTF8 = 1 << 11;

export const METHOD_STORE = 0;
export const METHOD_DEFLATE = 8;

export const VERSION_DEFAULT = 20;
export const VERSION_ZIP64 = 45;

/** 1980-01-01 00:00:00, the earliest DOS timestamp. Used for deterministic output. */
export const DOS_EPOCH = { date: (0 << 9) | (1 << 5) | 1, time: 0 };

/** 2107-12-31 23:59:58, the latest DOS timestamp (the year field has 7 bits). */
export const DOS_MAX = {
  date: (127 << 9) | (12 << 5) | 31,
  time: (23 << 11) | (59 << 5) | 29,
};

/** Converts to a DOS timestamp in local time, clamped to the representable range. */
export function toDosDateTime(date: Date): { date: number; time: number } {
  const year = date.getFullYear();
  if (year < 1980) return DOS_EPOCH;
  if (year > 2107) return DOS_MAX;
  return {
    date: ((year - 1980) << 9) | ((date.getMonth() + 1) << 5) | date.getDate(),
    time:
      (date.getHours() << 11) |
      (date.getMinutes() << 5) |
      (date.getSeconds() >> 1),
  };
}

export function fromDosDateTime(date: number, time: number): Date {
  return new Date(
    ((date >> 9) & 0x7f) + 1980,
    ((date >> 5) & 0x0f) - 1,
    date & 0x1f,
    (time >> 11) & 0x1f,
    (time >> 5) & 0x3f,
    (time & 0x1f) * 2,
  );
}
