更新の公開鍵の置き場
====================

自動更新は、ここにある公開鍵（*.pub.xml）で署名を確かめ、合ったものだけを入れます。
組み立て（build.ps1）のとき、ここにある *.pub.xml がすべて pptXepsUpdate.exe に入ります。

今は main.pub.xml（ふだん用）と spare.pub.xml（予備）の 2 つがあります。
鍵が 1 つもない組み立てでは、自動更新は何もしません（通信もしません）。


■ 最初に鍵を作る（1 回だけ）

  tools\new_key.ps1 -Name main  -PrivateDir <秘密の場所>
  tools\new_key.ps1 -Name spare -PrivateDir <main とは別の秘密の場所>

  main  … ふだんの公開で署名に使う
  spare … 予備。main をなくした・漏れたときのためのもの。ふだんは使わない

  秘密鍵（*.private.xml）は、このリポジトリに入れません（.gitignore でも止めています）。
  秘密鍵をどちらもなくすと、すでに入れた人に、自動更新で新しい版を届けられなくなります。
  秘密鍵が漏れると、漏れた鍵を持つ人が、にせの更新を作れるようになります。


■ 鍵を替える（main が漏れた・なくなったとき）

  1. 新しい鍵を作る:  tools\new_key.ps1 -Name main2 -PrivateDir <秘密の場所>
  2. keys から main.pub.xml を消す（main2.pub.xml と spare.pub.xml が残る）
  3. 版を上げて組み立て、spare の秘密鍵で署名して公開する
     （今入っている版は main と spare しか知らないので、spare で署名したものだけを受け付ける）
  4. その版が行きわたったら、次の版からは main2 で署名できる
