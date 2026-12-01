/**
 * Stable error surface of `@wae/open-excel`.
 *
 * Codes are contract, not prose: callers compare them, localize around them and
 * never parse the message. A failure therefore keeps its code even when the
 * text is translated.
 */

/** Every stable code the workbook surface may report. */
export const errorCodes = [
    'session/disposed',
    'session/argument-invalid',
    'session/budget-exceeded',
    'workbook/not-found',
    'document/revision-conflict',
    'io/read',
    'io/write',
    'io/exists',
    'io/failure',
    // Frozen published code of the 0.0.1 addon; the structured contract emits
    // `io/exists` instead. Kept so old bindings still name their code.
    'io/target-exists',
    'object/not-found',
    'object/unsupported',
    'format/unsupported',
    'format/invalid',
    'capability/not-implemented',
    'binding/failure',
] as const;

/** Union of {@link errorCodes}. */
export type OpenExcelErrorCode = (typeof errorCodes)[number];

/** Optional locators a failure can carry so callers can point at the object. */
export interface OpenExcelErrorDetails {
    readonly revision?: number;
    readonly sheetId?: string;
    /** A1-style cell address such as `B4`. */
    readonly cell?: string;
    /** Workbook format involved in the failure, without the leading dot. */
    readonly format?: string;
    /** Capability involved in the failure, e.g. `workbook.export`. */
    readonly feature?: string;
}

/** A payload that carries no parameters of its own. */
type NoParams = { readonly [key: string]: never };

/**
 * Frozen payload of every code.
 *
 * These shapes are contract: the binding validates against them and the product
 * renders copy from them, so a code never carries prose it has to be re-parsed.
 * Only the translation changes between locales, never the payload.
 */
export interface ErrorParamsByCode {
    'session/disposed': NoParams;
    'session/argument-invalid': { readonly reason: string };
    'session/budget-exceeded': NoParams;
    'workbook/not-found': NoParams;
    'document/revision-conflict': { readonly actual: number; readonly expected?: number };
    'io/read': { readonly path: string; readonly kind: string };
    'io/write': { readonly path: string };
    'io/exists': { readonly path: string };
    'io/failure': { readonly reason: string };
    'io/target-exists': NoParams;
    'object/not-found': { readonly kind: string; readonly id?: string };
    'object/unsupported': { readonly operation: string; readonly name: string };
    'format/unsupported': { readonly format: string };
    'format/invalid': { readonly format: string; readonly reason: string };
    'capability/not-implemented': { readonly feature: string };
    'binding/failure': { readonly reason: string; readonly code?: string };
}

/** Union of every frozen payload. */
export type OpenExcelErrorParams = ErrorParamsByCode[OpenExcelErrorCode];

/**
 * One failure as a discriminated union: narrowing on `code` narrows `params`.
 *
 * Callers branch on {@link OpenExcelFailure.code} and read the payload without a
 * cast, so no branch depends on the wording of a message.
 */
export type OpenExcelFailure = {
    [Code in OpenExcelErrorCode]: { readonly code: Code; readonly params: ErrorParamsByCode[Code] };
}[OpenExcelErrorCode];

/** Field kinds the validator understands; `?` marks an optional field. */
type FieldKind = 'string' | 'number' | 'string?' | 'number?';

const paramSpecs: Readonly<Record<OpenExcelErrorCode, Readonly<Record<string, FieldKind>>>> = {
    'session/disposed': {},
    'session/argument-invalid': { reason: 'string' },
    'session/budget-exceeded': {},
    'workbook/not-found': {},
    'document/revision-conflict': { actual: 'number', expected: 'number?' },
    'io/read': { path: 'string', kind: 'string' },
    'io/write': { path: 'string' },
    'io/exists': { path: 'string' },
    'io/failure': { reason: 'string' },
    'io/target-exists': {},
    'object/not-found': { kind: 'string', id: 'string?' },
    'object/unsupported': { operation: 'string', name: 'string' },
    'format/unsupported': { format: 'string' },
    'format/invalid': { format: 'string', reason: 'string' },
    'capability/not-implemented': { feature: 'string' },
    'binding/failure': { reason: 'string', code: 'string?' },
};

/** Why a payload was refused. */
export interface ErrorParamsRejection {
    /** `unknown-code`: the code is outside the contract; `malformed`: the payload does not match its shape. */
    readonly kind: 'unknown-code' | 'malformed';
    /** Machine-readable reason, e.g. `missing key `id``. */
    readonly reason: string;
}

/** Outcome of validating one payload against its code's frozen shape. */
export type ErrorParamsResult =
    | { readonly ok: true; readonly params: OpenExcelErrorParams }
    | { readonly ok: false; readonly rejection: ErrorParamsRejection };

/**
 * Validates one payload against its code's frozen shape.
 *
 * A payload must be a plain object carrying exactly the declared keys, each of
 * the declared type. Unknown codes, prose, arrays, missing keys, extra keys and
 * mistyped values are refused so nothing half-formed reaches a branch.
 */
export function parseErrorParams(code: string, payload: unknown): ErrorParamsResult {
    if (!isContractedCode(code)) {
        return { ok: false, rejection: { kind: 'unknown-code', reason: 'unknown code ' + code } };
    }
    if (typeof payload !== 'object' || payload === null || Array.isArray(payload)) {
        return { ok: false, rejection: { kind: 'malformed', reason: `${code} needs an object payload` } };
    }
    const spec = paramSpecs[code];
    const record = payload as Record<string, unknown>;
    for (const key of Object.keys(record)) {
        if (!(key in spec)) {
            return { ok: false, rejection: { kind: 'malformed', reason: 'unknown key ' + key + ' for ' + code } };
        }
    }
    for (const [key, kind] of Object.entries(spec)) {
        const optional = kind.endsWith('?');
        const value = record[key];
        if (value === undefined || (optional && value === null)) {
            if (optional) {
                continue;
            }
            return { ok: false, rejection: { kind: 'malformed', reason: 'missing key ' + key + ' for ' + code } };
        }
        const expected = kind.startsWith('number') ? 'number' : 'string';
        if (typeof value !== expected || (expected === 'number' && !Number.isFinite(value as number))) {
            return { ok: false, rejection: { kind: 'malformed', reason: 'key ' + key + ' must be a ' + expected + ' for ' + code } };
        }
    }
    return { ok: true, params: record as OpenExcelErrorParams };
}

/** Whether a code belongs to the frozen contract. */
export function isContractedCode(code: string): code is OpenExcelErrorCode {
    return Object.prototype.hasOwnProperty.call(paramSpecs, code);
}

/** How an inbound wire failure classifies before it becomes an error. */
type WireResolution =
    | { readonly kind: 'known'; readonly code: OpenExcelErrorCode; readonly params: OpenExcelErrorParams }
    | { readonly kind: 'unknown-code'; readonly code: string | null }
    | { readonly kind: 'malformed'; readonly code: OpenExcelErrorCode };

/**
 * Classifies one inbound code and payload.
 *
 * A known code with a matching payload is `known`. A code outside the contract
 * stays `unknown-code`, never dressed up as a known code. A known code whose
 * payload breaks the frozen shape is `malformed`. Only {@link OpenExcelError.fromWire}
 * turns a resolution into an instance, so no caller supplies a code of its own.
 */
function resolveWire(code: unknown, payload: unknown): WireResolution {
    if (typeof code !== 'string') {
        return { kind: 'unknown-code', code: null };
    }
    if (!isContractedCode(code)) {
        return { kind: 'unknown-code', code };
    }
    const parsed = parseErrorParams(code, payload);
    if (parsed.ok) {
        return { kind: 'known', code, params: parsed.params };
    }
    return { kind: 'malformed', code };
}

/** Options accepted by {@link OpenExcelError}. */
export interface OpenExcelErrorOptions {
    readonly recoverable?: boolean;
    readonly details?: OpenExcelErrorDetails;
    readonly cause?: unknown;
}

/** Every failure thrown or rejected by this package. */
export class OpenExcelError extends Error {
    /** The code and its frozen payload, as a discriminated union. */
    readonly failure: OpenExcelFailure;
    /** Whether retrying with different input or state can succeed. */
    readonly recoverable: boolean;
    /** Optional locators (`revision`, `sheetId`, `cell`, `format`, `feature`). */
    readonly details: OpenExcelErrorDetails;

    /** Only the factories and {@link NotImplementedError} may build one. */
    protected constructor(failure: OpenExcelFailure, message: string, options: OpenExcelErrorOptions = {}) {
        super(message, options.cause === undefined ? undefined : { cause: options.cause });
        this.name = 'OpenExcelError';
        this.failure = failure;
        this.recoverable = options.recoverable ?? false;
        this.details = Object.freeze({ ...options.details });
    }

    /** Stable, comparable code. */
    get code(): OpenExcelErrorCode {
        return this.failure.code;
    }

    /** Frozen parameters of {@link code}. */
    get params(): OpenExcelErrorParams {
        return this.failure.params;
    }

    /**
     * Wraps one failure reported by the native binding.
     *
     * The code decides the branch: a known code is validated against its frozen
     * payload, a code outside the contract stays an independent unknown branch,
     * and a payload that breaks its shape is malformed. Both of the latter land
     * on the structured `binding/failure` code while keeping the original code
     * and text as payload, so no branch depends on prose.
     */
    static fromWire(
        code: unknown,
        message: string,
        payload?: unknown,
        options: OpenExcelErrorOptions = {},
    ): OpenExcelError {
        const resolved = resolveWire(code, payload);
        let failure: OpenExcelFailure;
        if (resolved.kind === 'known') {
            failure = { code: resolved.code, params: resolved.params } as OpenExcelFailure;
        } else if (resolved.code === null) {
            failure = { code: 'binding/failure', params: { reason: message } };
        } else {
            failure = { code: 'binding/failure', params: { reason: message, code: resolved.code } };
        }
        return new OpenExcelError(failure, renderErrorCopy(failure.code, failure.params, message), options);
    }

    /** A local request whose input violates the declared contract. */
    static argumentInvalid(reason: string, options: OpenExcelErrorOptions = {}): OpenExcelError {
        return new OpenExcelError({ code: 'session/argument-invalid', params: { reason } }, reason, options);
    }

    /** The session was disposed and cannot serve another call. */
    static sessionDisposed(message: string, options: OpenExcelErrorOptions = {}): OpenExcelError {
        return new OpenExcelError({ code: 'session/disposed', params: {} }, message, options);
    }

    /** No handle is open for this workbook identity in the session. */
    static workbookNotOpen(id: string, options: OpenExcelErrorOptions = {}): OpenExcelError {
        return new OpenExcelError(
            { code: 'workbook/not-found', params: {} },
            `workbook \`${id}\` is not open in this session`,
            options,
        );
    }

    /** The requested output format is not offered by this build. */
    static unsupportedFormat(
        format: string,
        message: string,
        options: OpenExcelErrorOptions = {},
    ): OpenExcelError {
        return new OpenExcelError(
            { code: 'format/unsupported', params: { format } },
            message,
            { ...options, details: { ...options.details, format } },
        );
    }

    /** A declared capability is not wired in this build. */
    static notImplemented(
        feature: string,
        message = `\`${feature}\` is not implemented yet`,
        options: OpenExcelErrorOptions = {},
    ): OpenExcelError {
        return new OpenExcelError(
            { code: 'capability/not-implemented', params: { feature } },
            message,
            { ...options, details: { ...options.details, feature } },
        );
    }

    /** A local failure outside the native contract, kept structured. */
    static bindingFailure(reason: string, options: OpenExcelErrorOptions = {}): OpenExcelError {
        return new OpenExcelError(
            { code: 'binding/failure', params: { reason } },
            renderErrorCopy('binding/failure', { reason }, reason),
            options,
        );
    }
}

/**
 * Reported by declared methods whose backing capability is not wired yet.
 *
 * The scaffold uses one code for every unimplemented entry point instead of
 * inventing per-method placeholders; each method drops this rejection as it is
 * implemented, and the code disappears with the last one.
 */
export class NotImplementedError extends OpenExcelError {
    constructor(feature: string, message = `\`${feature}\` is not implemented yet`) {
        super({ code: 'capability/not-implemented', params: { feature } }, message, {
            recoverable: false,
            details: { feature },
        });
        this.name = 'NotImplementedError';
    }
}

/** Narrows an unknown thrown value to {@link OpenExcelError}. */
export function isOpenExcelError(value: unknown): value is OpenExcelError {
    return value instanceof OpenExcelError;
}

/**
 * Product copy for each stable code, rendered from its typed `params`.
 *
 * The binding's own text is only a fallback for codes this catalog does not
 * carry yet; the machine-readable `code` and `params` never depend on locale.
 */
const messageCatalog: Readonly<Record<string, Readonly<Record<string, string>>>> = {
    en: {
        'session/disposed': 'the OpenExcel session has been disposed; create a new instance',
        'session/argument-invalid': 'the request was rejected: {reason}',
        'session/budget-exceeded': 'the operation exceeded the session budget',
        'workbook/not-found': 'no workbook is open for this handle',
        'document/revision-conflict': 'the workbook changed at revision {actual}; the edit expected {expected}',
        'io/read': 'could not read `{path}` ({kind})',
        'io/write': 'could not publish `{path}`',
        'io/exists': '`{path}` already exists; pass overwrite to replace it',
        'io/failure': 'the file operation failed: {reason}',
        'object/not-found': 'the `{kind}` `{id}` was not found',
        'object/unsupported': 'the `{operation}` `{name}` is not supported by this build',
        'format/unsupported': '`{format}` is not an offered format',
        'format/invalid': 'the `{format}` input is invalid: {reason}',
        'capability/not-implemented': 'the `{feature}` capability is not implemented yet',
        'binding/failure': 'the native binding reported a failure: {reason}',
    },
    'zh-CN': {
        'session/disposed': 'OpenExcel 会话已释放；请创建新实例',
        'session/argument-invalid': '请求被拒绝：{reason}',
        'session/budget-exceeded': '操作超出会话预算',
        'workbook/not-found': '该句柄没有打开的工作簿',
        'document/revision-conflict': '工作簿已变更到修订 {actual}；本次编辑期望 {expected}',
        'io/read': '无法读取 `{path}`（{kind}）',
        'io/write': '无法发布 `{path}`',
        'io/exists': '`{path}` 已存在；传入 overwrite 以替换',
        'io/failure': '文件操作失败：{reason}',
        'object/not-found': '未找到 `{kind}` `{id}`',
        'object/unsupported': '此构建不支持 `{operation}` `{name}`',
        'format/unsupported': '`{format}` 不是可提供的格式',
        'format/invalid': '`{format}` 输入无效：{reason}',
        'capability/not-implemented': '`{feature}` 能力尚未实现',
        'binding/failure': '原生绑定返回了失败：{reason}',
    },
};

let currentLocale = 'en';

/** Selects the locale used to render error copy; `zh*` maps to `zh-CN`. */
export function setErrorLocale(tag: string): void {
    currentLocale = tag.toLowerCase().startsWith('zh') ? 'zh-CN' : 'en';
}

/**
 * Renders the product copy for a code and its params.
 *
 * Unknown codes and missing translations fall back to the binding's own text,
 * so a replaced or removed native message never changes which branch a caller
 * takes: that branch is decided by `code` and `params`.
 */
export function renderErrorCopy(code: string, params: OpenExcelErrorParams, fallback: string): string {
    const template = messageCatalog[currentLocale]?.[code];
    if (template === undefined) {
        return fallback;
    }
    const payload = params as Readonly<Record<string, unknown>>;
    let complete = true;
    const rendered = template.replace(/\{(\w+)\}/g, (match, key: string) => {
        if (payload[key] === undefined) {
            complete = false;
            return match;
        }
        return String(payload[key]);
    });
    return complete ? rendered : fallback;
}
