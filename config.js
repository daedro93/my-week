// My Week settings. Nothing in this file is secret.
window.WEEK_CONFIG = {
  // Step 2 of SETUP.md: paste the "Application (client) ID" from your Microsoft app registration here.
  CLIENT_ID: '5fc4bd1f-5940-471b-90d4-8a379c2fdedd',

  // Step 3: after your first sign-in, the page shows an "owner code". Paste it here.
  // From then on, the page only opens for your Microsoft account.
  OWNER_HASH: '277a32350a61e0b3cc29bc26ee3d9bd1',

  // Your Cloudflare recipe fetcher (cloudflare/recipe-fetcher.js), for "Add from a web address".
  // Looks like https://my-week-recipes.YOURNAME.workers.dev
  RECIPE_FETCHER: 'https://my-week-recipes.daedro93.workers.dev'
};
