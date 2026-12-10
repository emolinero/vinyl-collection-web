import { execFileSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import { parseArgs } from 'node:util';

const cwd = fileURLToPath(new URL('.', import.meta.url));

function claspJson(args) {
  const output = execFileSync('clasp', ['--json', ...args], {
    cwd,
    encoding: 'utf8',
    stdio: ['ignore', 'pipe', 'inherit'],
  });

  return output.trim() ? JSON.parse(output) : null;
}

try {
  const { values } = parseArgs({
    options: {
      'dry-run': { type: 'boolean' },
      'deployment-id': { type: 'string' },
      'force-manifest': { type: 'boolean' },
    },
  });

  const deployments = claspJson(['list-deployments']);
  const versioned = deployments.filter(deployment =>
    deployment.deploymentId && Number.isInteger(deployment.versionNumber) && deployment.versionNumber > 0
  );

  const defaultDeploymentId = versioned.length === 1 ? versioned[0].deploymentId : undefined;
  const targetId = values['deployment-id'] ?? defaultDeploymentId;
  const deployment = versioned.find(item => item.deploymentId === targetId);

  if (!deployment) {
    throw new Error('Elegí una implementación versionada con --deployment-id. Para ver las disponibles, ejecutá clasp list-deployments.');
  }

  const { deploymentId, versionNumber, description } = deployment;
  console.log(`Implementación ${deploymentId} (versión actual ${versionNumber}).`);

  if (values['dry-run']) {
    console.log('Simulación. No se subieron archivos ni se publicó una versión.');
  } else {
    const pushArgs = values['force-manifest'] ? ['push', '--force'] : ['push'];
    const uploaded = claspJson(pushArgs);
    if (!Array.isArray(uploaded)) {
      throw new Error('clasp omitió la subida. Si el cambio en appsscript.json es intencional, repetí el comando con --force-manifest.');
    }

    console.log(uploaded.length ? `Archivos subidos: ${uploaded.length}.` : 'El código ya está subido a Apps Script.');
    const updateArgs = ['update-deployment', deploymentId];
    if (description) updateArgs.push('--description', description);
    execFileSync('clasp', updateArgs, { cwd, stdio: 'inherit' });
  }
} catch (error) {
  console.error(error.message);
  process.exitCode = 1;
}
