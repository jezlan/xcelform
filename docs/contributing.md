# 🤝 Contributing

[← Back to README](../README.md)

Thanks for helping! Bug reports, docs fixes, translations and features are all welcome.

## Set up

```bash
cd ~/frappe-bench
bench get-app xcelform https://github.com/jezlan/xcelform.git
bench --site your-site install-app xcelform
bench --site your-site set-config developer_mode 1
```

## Run the tests

```bash
bench --site your-site set-config allow_tests true
bench --site your-site run-tests --app xcelform
```

The same tests run on GitHub for every pull request.

## Add a translation

All labels and messages are collected in `xcelform/locale/main.pot`.

```bash
# start a new language, for example Arabic
bench create-po-file ar --app xcelform
# translate xcelform/locale/ar.po, then build
bench compile-po-to-mo --app xcelform --locale ar
```

After adding new messages to the code, refresh the template with `bench generate-pot-file --app xcelform`.

## Send a pull request

1. Create a branch from `main`, such as `feat/my-idea` or `fix/my-bug`.
2. Keep commits small, with messages like `feat: ...`, `fix: ...`, `docs: ...`.
3. Add or update tests for what you changed.
4. Open the pull request and describe what it does and how you tested it.

Not sure where to start? Open an [issue](https://github.com/jezlan/xcelform/issues) and ask.
