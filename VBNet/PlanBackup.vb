Imports System.IO

''' <summary>
''' 入荷予定ファイルのバックアップ。
''' </summary>
''' <remarks>
''' <para>保存先は、各オーダーフォルダの中の BackupFolder（既定は backup）。
''' ファイル名は「入荷予定_yyyyMMdd_HHmmss.xlsx」のように、変更する前のファイルに日時を付けたもの。</para>
''' <para>作る（<see cref="Create"/>）と、古い世代を消す（<see cref="Prune"/>）を分けているのは、
''' 受信ファイルの処理が失敗したとき、その回のバックアップは元に戻すときに消すので、
''' 世代の整理は成功したときだけ行いたいため。</para>
''' </remarks>
Friend Module PlanBackup
    ''' <summary>
    ''' 入荷予定ファイルを日時付きでバックアップする。作ったファイルのパスを返す（バックアップしないときは Nothing）。
    ''' 古い世代の整理は、受信ファイルの処理が成功したときに Prune で行う
    ''' </summary>
    ''' <param name="planPath">入荷予定ファイルのパス（変更する前に呼ぶ）</param>
    ''' <param name="s">設定（BackupGenerations が 0 以下ならバックアップしない）</param>
    ''' <returns>作ったバックアップのパス。バックアップしないときは Nothing</returns>
    Friend Function Create(planPath As String, s As Settings) As String
        If s.BackupGenerations <= 0 Then Return Nothing

        Dim dir As String = Path.Combine(Path.GetDirectoryName(planPath), s.BackupFolder)
        Directory.CreateDirectory(dir)
        Dim baseName As String = Path.GetFileNameWithoutExtension(planPath)
        Dim ext As String = Path.GetExtension(planPath)
        ' 同じ秒に2回バックアップしたとき（1回の実行で同じオーダーが複数の受信ファイルに載っていたときなど）は _2, _3 … を付ける
        Dim dest As String = FileUtil.UniquePath(Path.Combine(dir, $"{baseName}_{DateTime.Now:yyyyMMdd_HHmmss}{ext}"))
        File.Copy(planPath, dest)
        Return dest
    End Function

    ''' <summary>バックアップの古い世代を整理する。ファイル名の日時順で新しいものから世代数だけ残す</summary>
    ''' <remarks>
    ''' <para>ファイルの更新日時ではなくファイル名の日時で並べる。
    ''' File.Copy はコピー元の更新日時を引き継ぐので、バックアップの更新日時は「バックアップした日時」にならないため。
    ''' 日時は yyyyMMdd_HHmmss なので、ファイル名を文字コード順に並べれば日時順になる。</para>
    ''' <para>整理するのは、今回バックアップを作ったフォルダだけ（バックアップが増えるのはそのフォルダだけなので）。</para>
    ''' <para>消せないファイルがあっても、エラーにはしない（次の整理で消す）。</para>
    ''' </remarks>
    ''' <param name="createdBackups">今回作ったバックアップのパス。これらのフォルダで整理する</param>
    ''' <param name="s">設定（BackupGenerations = 残す世代数）</param>
    Friend Sub Prune(createdBackups As IEnumerable(Of String), s As Settings)
        If s.BackupGenerations <= 0 Then Return
        Dim planBase As String = Path.GetFileNameWithoutExtension(s.PlanFileName)
        Dim ext As String = Path.GetExtension(s.PlanFileName)
        For Each dir As String In createdBackups.Select(Function(b) Path.GetDirectoryName(b)).Distinct(StringComparer.OrdinalIgnoreCase)
            Try
                ' 「入荷予定_*.xlsx」を新しい順に並べ、BackupGenerations 個より後ろ（古いもの）を消す
                For Each old In Directory.GetFiles(dir, $"{planBase}_*{ext}") _
                        .OrderByDescending(Function(f) Path.GetFileName(f), StringComparer.Ordinal) _
                        .Skip(s.BackupGenerations)
                    Try
                        File.Delete(old)
                    Catch
                        ' 消せないものは次回に回す
                    End Try
                Next
            Catch
                ' 整理できなくても処理には影響しない
            End Try
        Next
    End Sub
End Module
