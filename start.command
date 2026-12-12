#!/bin/bash
# ダブルクリックで「曲の終了時間メモ」を起動する（Mac 用）
cd "$(dirname "$0")" || exit 1

if ! command -v python3 >/dev/null 2>&1; then
  echo "Python 3 が見つかりません。"
  echo "ターミナルで次を実行し、表示に従ってインストールしてください："
  echo "  xcode-select --install"
  echo "（または https://www.python.org/downloads/ から入れられます）"
  read -r -p "Enter キーで閉じます" _
  exit 1
fi
if ! command -v git >/dev/null 2>&1; then
  echo "git が見つからないので、最新版の取り込みはせずに起動します。"
  echo "（入れるには、ターミナルで xcode-select --install）"
fi

python3 server.py
