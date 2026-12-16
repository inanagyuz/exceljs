const fs = require('fs');
const {unzipSync} = require('fflate');

unzipSync(fs.readFileSync(process.argv[2]), {
  filter({name, size, originalSize}) {
    if (!name.endsWith('/')) console.log(name, size, originalSize);
    return false;
  },
});
