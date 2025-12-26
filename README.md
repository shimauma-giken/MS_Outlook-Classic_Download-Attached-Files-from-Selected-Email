# MS_Outlook-Classic_Download Attached Files from Selected Email
番外：Outlook-Classicで選択されたメールの添付資料を一括ダウンロードする方法

## 準備

1. Windowsに任意のフォルダを作成。

    例ではC;\temp

1. VBAを利用できるようにする。

    ファイル > オプション > リボンのユーザ設定 > ☑開発
    ![alt text](image.png)

1. メニュー：開発 > Visual Basic

1. 標準モジュールを新規作成  

    標準モジュール（右クリック）> 挿入 > 標準モジュール

1. 下記コードを入力して保存  

    ```VB
    Sub SaveAttachmentsFromSelectedEmails()
        Dim olItem As MailItem
        Dim olAttach As Attachment
        Dim savePath As String

        savePath = "C:\temp\"  ' 保存先を指定

        For Each olItem In Application.ActiveExplorer.Selection
            For Each olAttach In olItem.Attachments
                olAttach.SaveAsFile savePath & olAttach.FileName
            Next
        Next

        MsgBox "    一括保存完了！"
    End Sub
    ```

# 実行方法

1. Outlook Classicで対象のメールを選択（複数可）  

    開発 > マクロ > SaveAttachmentsFromSelectedEmails()

1. 終了すると「一括保存完了」のポップアップが表示される