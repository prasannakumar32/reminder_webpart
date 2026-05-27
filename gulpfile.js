const gulp = require('gulp');
const { spawn } = require('child_process');

function runCommand(command, args) {
  return new Promise((resolve, reject) => {
    const proc = spawn(command, args, { stdio: 'inherit', shell: true });
    proc.on('close', (code) => {
      if (code !== 0) {
        reject(new Error(`Command failed with exit code ${code}`));
      } else {
        resolve();
      }
    });
  });
}

gulp.task('bundle', async () => {
  const isShip = process.argv.includes('--ship') || process.argv.includes('-p');
  // In Heft, 'build' replaces 'bundle'. We use 'test --clean' to mimic the full build pipeline.
  const args = isShip ? ['heft', 'test', '--clean', '--production'] : ['heft', 'test', '--clean'];
  console.log(`\n[gulpfile] Intercepted gulp command. Redirecting to: npx ${args.join(' ')}...\n`);
  await runCommand('npx', args);
});

gulp.task('package-solution', async () => {
  const isShip = process.argv.includes('--ship') || process.argv.includes('-p');
  const args = isShip ? ['heft', 'package-solution', '--production'] : ['heft', 'package-solution'];
  console.log(`\n[gulpfile] Intercepted gulp command. Redirecting to: npx ${args.join(' ')}...\n`);
  await runCommand('npx', args);
});

gulp.task('clean', async () => {
  console.log(`\n[gulpfile] Intercepted gulp command. Redirecting to: npx heft clean...\n`);
  await runCommand('npx', ['heft', 'clean']);
});

gulp.task('serve', async () => {
  console.log(`\n[gulpfile] Intercepted gulp command. Redirecting to: npx heft start...\n`);
  await runCommand('npx', ['heft', 'start', '--clean']);
});
