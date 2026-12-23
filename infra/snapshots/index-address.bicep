// Evaluates infra/index-address.bicep, the function the templates check an
// index address with, over the cases in index-address.bicepparam. Deploys
// nothing. src/__tests__/indexAddress.test.ts reads the snapshot's outputs.
import { indexUrlProblem } from '../index-address.bicep'

@description('URLs indexUrlProblem must accept (want true) or refuse (want false).')
param urlCases array

output urlResults array = map(urlCases, c => { label: c.label, url: c.url, want: c.want, got: empty(indexUrlProblem(c.url)), problem: indexUrlProblem(c.url) })
