import { spawnSync } from 'node:child_process';

function run(args, label) {
  const command = `npx ${args.map((part) => (part.includes(' ') ? `"${part}"` : part)).join(' ')}`;
  const result = spawnSync(command, {
    stdio: 'inherit',
    shell: true
  });
  if (result.error) {
    throw result.error;
  }

  if (result.status !== 0) {
    throw new Error(`${label} failed with exit code ${result.status ?? 'unknown'}`);
  }
}

try {
  run(['office-addin-dev-certs', 'install'], 'Certificate install');
  run(['office-addin-dev-certs', 'verify'], 'Certificate verify');
  console.log('\nBootstrap complete. Start the server with: npm start');
} catch (error) {
  console.error(error instanceof Error ? error.message : error);
  process.exit(1);
}
