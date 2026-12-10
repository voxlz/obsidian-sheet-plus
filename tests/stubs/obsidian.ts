/**
 * The `obsidian` package ships types only, so unit tests that pull in modules
 * using `moment` need a runtime stand-in.
 */
export const moment = {
  locale: () => 'en',
}
