# @openthesis/document-schema

TypeScript types and validation for OpenThesis documents: theses, journal articles and Chinese official documents (公文, GB/T 9704-2012), plus the template DSL the parser emits and the renderer reads.

```ts
import { validateDocument, formatIssues } from '@openthesis/document-schema';

const issues = validateDocument(content);
if (issues.length) console.error(formatIssues(issues));
```

Most people want the command line instead: [`@openthesis/cli`](https://www.npmjs.com/package/@openthesis/cli).

Source and documentation: <https://github.com/Gluxggg/OpenThesis>
