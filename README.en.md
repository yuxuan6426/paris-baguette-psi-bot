[简体中文](README.md) · [Product page](https://yuxuan6426.github.io/paris-baguette-psi-bot/?lang=en)

# Paris Baguette Store Monthly Close Assistant

[Download the Windows installer v1.0.0](https://github.com/yuxuan6426/paris-baguette-psi-bot/releases/latest/download/paris-baguette-psi-bot-setup-1.0.0.exe)

Paris Baguette's monthly close aligns sales, inventory, and purchasing records across a cycle that runs from the 26th of the prior month through the 25th of the current month. The assistant applies that period to one records folder, prepares the close results, and lists items for staff review.

## Before and after

- Before, staff gathered cross-month records by hand and checked dates and purchasing differences one file at a time.
- Now, the store's close period is applied consistently, with items that need a person clearly listed for review.

## Get started

Install and launch the app. The first run loads the Paris Baguette close team. Add your own model provider, then choose this month's records folder. Original files stay on this computer, and results are written to a sibling output folder.

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="assets/architecture-en-dark.svg">
  <img alt="Paris Baguette monthly close workflow" src="assets/architecture-en-light.svg" width="100%">
</picture>

## Related projects

- [Paris Baguette ASC workflow](https://github.com/yuxuan6426/paris-baguette-psi)
- [Molly Tea ASC workflow](https://github.com/yuxuan6426/molly-store-psi)
- [Fan Deng Bookstore ASC workflow](https://github.com/yuxuan6426/fandeng-bookstore-psi)
- [Molly Tea assistant](https://github.com/yuxuan6426/molly-psi-bot) · [Fan Deng Bookstore assistant](https://github.com/yuxuan6426/fandeng-psi-bot)

Apache-2.0. The upstream LICENSE and NOTICE remain in this repository.

<details>
<summary>Developer notes</summary>

Built from OpenMausBot v0.1.209. Requires Node.js 24 and pnpm 10. Run pnpm install, then pnpm dev.

</details>
