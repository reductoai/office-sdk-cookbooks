import { Schema } from "effect";

/** A refusal the caller sees as `{ error }` with this status. */
export class HttpError extends Schema.TaggedError<HttpError>()("HttpError", {
  status: Schema.Number,
  message: Schema.String,
}) {}

export const notFound = (message = "not found") => new HttpError({ status: 404, message });
export const badRequest = (message: string) => new HttpError({ status: 400, message });
export const forbidden = (message: string) => new HttpError({ status: 403, message });
export const unauthorized = (message = "no access to this file") => new HttpError({ status: 401, message });

/** The docserver answered with an error, or could not be reached. */
export class DocserverError extends Schema.TaggedError<DocserverError>()("DocserverError", {
  status: Schema.Number,
  message: Schema.String,
}) {}
