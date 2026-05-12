# Outlook Mail Distill Skill

Outlookメール群を、AIが使える業務スキルへ蒸留するためのローカル前処理スキルです。

## 対応ルート

1. **Outlookアプリから直接吸い出す**: `scripts/outlook_com_export.py`
   - Windows + Outlook + pywin32 が必要
   - OST/PST/Exchangeメールボックスのうち、Outlookで見えているフォルダを読めます
   - 件名、送信者、宛先、CC、本文、日付でフィルター可能

2. **PST/OSTファイルを直接読む**: `scripts/pff_export_jsonl.py`
   - libpff/pypff Python bindings が必要
   - 環境依存が強いので、失敗する場合はOutlook COMルート推奨

3. **pffexportでPST/OSTを展開してから読む**: `scripts/pffexport_then_parse.py`
   - libpff tools の `pffexport` が必要

4. **EML/TXT/MD/CSVを読む**: `scripts/distill_outlook_mail.py parse`

## 推奨フロー

```bash
# 1. Outlookアプリから対象フォルダを吸い出す
python scripts/outlook_com_export.py \
  --folder "AI蒸留対象" \
  --subject "GDR" \
  --from-contains "example.com" \
  --after 2025-01-01 \
  --max-records 500 \
  --output output/outlook_records.jsonl

# 2. 簡易マスク
python scripts/distill_outlook_mail.py redact \
  output/outlook_records.jsonl \
  output/outlook_records.redacted.jsonl

# 3. 件名・スレッド単位でクラスタ化
python scripts/distill_outlook_mail.py cluster \
  output/outlook_records.redacted.jsonl \
  output/clusters.md
```

## フィルター設定ファイルを使う例

```bash
python scripts/outlook_com_export.py \
  --folder "Inbox/ProjectA" \
  --config config/filter_config.example.json \
  --output output/projectA.jsonl
```

## PST/OST直接読み取りの例

```bash
python scripts/pff_export_jsonl.py \
  --input archive.pst \
  --subject "DRC" \
  --from-contains "example.com" \
  --output output/pff_records.jsonl
```

## 注意

- 会社メールを扱う場合は、必ずローカル・承認済み環境で実行してください。
- OSTは同期キャッシュなので、全メールが入っているとは限りません。
- 添付ファイルの保存はデフォルトOFFです。必要な場合のみ有効化してください。
- `redact` は簡易マスクです。機密レビューは人間が行ってください。
