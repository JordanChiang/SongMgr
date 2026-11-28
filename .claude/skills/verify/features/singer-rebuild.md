# 重建歌庫歌手

歌手管理 › 歌手管理 的「重建歌庫歌手」：清空歌庫的 `ktv_Singer`，再從 `ktv_Song` 每位歌手的歌曲反推歌手類別重新寫入。歌手得到明確類別時，他自己（不含合唱）仍是「其他」或「新進歌星」的歌曲也改成這個類別（`SongLibraryStore.UpdateProvisionalSongSingerType`），並在操作記錄寫一筆「【歌手管理】重建歌庫歌手: 已將 N 位歌手共 N 首歌曲…」；其他歌曲不動，檔案也不搬。歌庫維護裡也會呼叫同一段（`Common_RebuildSingerDataTask`，`TooltipName` 是 `SongMaintenance`）。

## Sub-features

- 一位歌手一筆，類別取自他的歌曲：同一位歌手的歌曲類別不一致時，明確類別（男、女、團體、外國男、外國女、外國團體）和合唱優先，最多首的勝出，同數取編號小的；「其他」(7)、「新進歌星」(10) 只在沒有別的類別時才用（`ProvisionalSingerType.ChooseForSinger`）。類別 8、9 和大於 10 的不算。
- 歌手庫 `ktv_AllSinger` 有的歌手，改用歌手庫的名稱和類別。
- 合唱歌（類別 3）拆出每位合唱歌手；歌庫歌手裡沒有的才補上，類別取歌手庫，沒有就給「新進歌星」。

## How to get to it (user POV)

1. 歌手管理分頁，按「重建歌庫歌手」。
2. 「確認提示」按「是(Y)」。
3. 等狀態列出現「總共重建 N 位歌手資料,共花費 N 秒完成。」，右上的歌手統計會更新。

## Driving it with AppSession

現有測試：`SingerTypeEndToEndTests.重建歌庫歌手_takes_the_definite_type_when_a_singers_songs_disagree`（篩選 `Category=EndToEnd&FullyQualifiedName~重建歌庫歌手`）。

```csharp
app.WriteSettings(6);
app.InsertSong("300001", "台語", "潘姵莉", "花香香");            // InsertSong 一律寫類別 0
app.Execute("update ktv_Song set Song_SingerType = 7 where Song_Id = '300001'");
app.Start();
app.Click("重建歌庫歌手", onTab: "歌手管理");
app.Answer("確認提示", "是(Y)");
AppSession.WaitUntil(() => app.Value("SingerMgr_Tooltip_Label").StartsWith("總共重建"), 60, "重建歌庫歌手 to finish");
```

證明它能用的結果：讀沙盒的 `ktv_Singer`，每位歌手的 `Singer_Type` 符合上面的規則；`ktv_Song` 只有得到明確類別的歌手、原本是 7 或 10 的單曲變成歌手的類別，其餘不變；`end.png` 的歌手統計和資料庫一致。

## Gotchas

- 要讓舊行為（Access `First()` 取第一首）挑到暫定類別，暫定類別的歌要先插入。
- 歌手庫 `CrazySongMgr.mdb` 是真的整份歌手資料，測試用的歌手名稱要選歌手庫裡沒有的（例如「潘姵莉」，歌手庫只有「潘佩莉」），不然類別會被歌手庫蓋掉。
