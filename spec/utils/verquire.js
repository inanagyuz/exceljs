/* eslint-disable import-x/no-dynamic-require */

module.exports = function verquire(path) {
  return path === 'exceljs' ? require('../..') : require(`../../lib/${path}`);
};
