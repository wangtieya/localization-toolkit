# Language check sample

This CSV is a tiny English UI batch with one wrong-language row.

```powershell
$env:XAI_API_KEY = "your_key"
python 03_ai_assisted_checks/language_check_grok.py examples/language_check/en.csv
```

Expected shape of the output file `en_grok_checked.csv`:

| id | text | expected_language | Result | Reason |
| --- | --- | --- | --- | --- |
| 1 | Start Game | en | Correct | |
| 2 | Save changes before leaving | en | Correct | |
| 3 | 开始游戏 | en | Incorrect | text is Chinese |
| 4 | 12345 | en | Correct | |
| 5 | https://example.com | en | Correct | |

Exact wording of `Reason` depends on the model. Rows 4 and 5 are accepted locally because they contain no letters.
