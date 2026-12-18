[简体中文](README.md) · [Product page](https://yuxuan6426.github.io/fandeng-psi-bot/?lang=en)

# Fan Deng Bookstore Monthly Close Assistant

[Download the Windows installer v1.0.0](https://github.com/yuxuan6426/fandeng-psi-bot/releases/latest/download/fandeng-psi-bot-setup-1.0.0.exe)

Fan Deng Bookstore's month-end close runs in two stages. First, the assistant prepares a review draft and leaves time for staff to check it. After that review, it produces the final files and saves only confirmed process knowledge.

## Before and after

- Before, draft preparation, staff review, and final delivery could get compressed into one pass.
- Now, the review draft comes first. Staff confirm the open items before the final files are generated.

## Get started

Install and launch the app. The first run loads the Fan Deng Bookstore close team. Add your own model provider, choose this month's records folder, and run the first stage. Review the draft and open items, then run the second stage to create the final files. Original records stay on this computer, and results are written to a sibling output folder.

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="assets/architecture-en-dark.svg">
  <img alt="Fan Deng Bookstore two-stage monthly close workflow" src="assets/architecture-en-light.svg" width="100%">
</picture>

## Related projects

- [Fan Deng Bookstore ASC workflow](https://github.com/yuxuan6426/fandeng-bookstore-psi)
- [Molly Tea ASC workflow](https://github.com/yuxuan6426/molly-store-psi)
- [Paris Baguette ASC workflow](https://github.com/yuxuan6426/paris-baguette-psi)
- [Molly Tea assistant](https://github.com/yuxuan6426/molly-psi-bot) · [Paris Baguette assistant](https://github.com/yuxuan6426/paris-baguette-psi-bot)

Apache-2.0. The upstream LICENSE and NOTICE remain in this repository.

<details>
<summary>Developer notes</summary>

Built from OpenMausBot v0.1.209. Requires Node.js 24 and pnpm 10. Run pnpm install, then pnpm dev.

</details>
