# Development

## Live smoke test

The normal test suite uses mocked `fetch`. With real credentials in the
environment you can run a read-only live smoke test that counts subscribed SKUs:

```sh
npm run smoke:live
```
