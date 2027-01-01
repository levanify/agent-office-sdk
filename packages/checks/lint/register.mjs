/** The one register of packages, lowest first. In the product each package names its own group, so adding an artifact type changes nothing here. */
export const layers = [
  ['core'],
  ['ooxml'],
  ['draw'],
  ['sheet', 'deck', 'doc', 'pdf'],
  ['server', 'react', 'office-addins'],
  ['app', 'plugin'],
]
const types = `(${[...layers[2], ...layers[3]].join('|')})`
export const engines = new Set([...layers[0], ...layers[1], ...layers[2], ...layers[3], 'office-addins'])
export const actionKinds = ['reads', 'readsParts', 'writes', 'finds', 'makes', 'undoes', 'personOnly', 'needsPerson']
/** One kind of file: where it stands, what it holds, where it runs and which folders of its package it may use. */
export const place = (path, holds, runs, uses, more = {}) => ({
  path,
  pattern: new RegExp(
    `^${path.replaceAll('.', '\\.').replace('{type}', types).replaceAll('*', '[a-z0-9-]+')}(\\.hot|\\.data|\\.cases|\\.test)?\\.tsx?$`,
  ),
  folder: path.replace(/^packages\/([\w-]+|\{type\})\/src\//, '').replace(/(\/?\*)+$/, ''),
  holds,
  runs,
  uses,
  ...more,
})
