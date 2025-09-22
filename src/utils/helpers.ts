// TODO: nice to have a version of this for type assertions
// eslint-disable-next-line @typescript-eslint/no-explicit-any
export function assert(test: boolean, ...rest: any[]): void | Error {
  if (!test) {
    throw new Error('Error: ' + JSON.stringify(rest));
  }
}
