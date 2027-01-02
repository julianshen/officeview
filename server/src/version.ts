/** The server's version: the library's, since both are cut from one release tag. Recorded in each audit row, so an
 * investigator knows which build (and so which renderer and fonts) served a page. */
import pkg from '../../package.json'

export const SERVER_VERSION: string = pkg.version
