import { handle } from '../../lib/app.mjs';
export default (request) => handle(request);
export const config = { path: '/api/*' };
