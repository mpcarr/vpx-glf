module.exports = function (grunt) {
  const sources = ['src/**/*.vbs', '!src/unittests/**/*.vbs', '!src/**/*.test.vbs'];
  grunt.initConfig({
    concat: {
      vpx: {
        src: ['vpx-bcp.vbs'].concat(sources),
        dest: './vpx-glf.vbs',
      },
      core: {
        src: sources,
        dest: './vpx-glf-core.vbs',
      },
    },
    watch: {
      vpx: {
        files: ['src/**/*.vbs', 'vpx-bcp.vbs', 'bcp-dependency.json'],
        tasks: ['build'],
        options: {
          atBegin: true
        }
      },
    }

  });

  grunt.loadNpmTasks('grunt-contrib-concat');
  grunt.loadNpmTasks('grunt-contrib-watch');
  //grunt.loadNpmTasks('grunt-exec');


  grunt.registerTask('verify-bcp', 'Verify the pinned standalone dependency.', function () {
    const crypto = require('crypto');
    const dependency = grunt.file.readJSON('bcp-dependency.json');
    const source = grunt.file.read('vpx-bcp.vbs').replace(/\r\n/g, '\n');
    const checksum = crypto.createHash('sha256').update(source).digest('hex');
    if (checksum !== dependency.sha256) {
      grunt.fail.fatal('vpx-bcp.vbs differs from bcp-dependency.json. Update the standalone release and pin together.');
    }
  });
  grunt.registerTask('build', ['verify-bcp', 'concat:vpx', 'concat:core']);
  grunt.registerTask('default', ['build']);

};
