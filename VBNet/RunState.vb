Imports System.IO

''' <summary>
''' 1つの受信ファイルを処理する間に行った変更の記録。途中でエラーになったら、これを使って元に戻す。
''' </summary>
''' <remarks>
''' <para>エラーになった受信ファイルは処理済フォルダへ移動しないので、次の実行でもう一度取り込む。
''' このとき、途中までマージした入荷予定ファイルをそのままにしておくと、
''' 今回追加した行がもう入荷予定ファイルにあるので、次の実行では「上書き」と判定されて「新規」が消えてしまう。
''' そのため、受信ファイル単位で「全部できたか、何もしなかったか」のどちらかにそろえる。</para>
''' <para>元に戻さないもの: オーダーフォルダの名前の付け直し（次の実行でも同じ名前になるので影響がない）。</para>
''' </remarks>
Public NotInheritable Class FileChanges
    ''' <summary>
    ''' 入荷予定ファイルのパス → 変更する前のファイルの中身（バイト列）。
    ''' この受信ファイルで初めて触る前に記録する。ファイルが無かったとき（この回で新しく作るとき）は Nothing。
    ''' </summary>
    Public ReadOnly Property PlanOriginals As New Dictionary(Of String, Byte())(StringComparer.OrdinalIgnoreCase)

    ''' <summary>
    ''' この受信ファイルで初めて <see cref="RunContext.ProcessedFolders"/>（今回分割ファイルを作ったフォルダ）に加えたフォルダ。
    ''' 元に戻すときは、そこから外す。
    ''' </summary>
    Public ReadOnly Property AddedFolders As New List(Of String)()

    ''' <summary>old フォルダへ移動した分割CSV（移動先のパス）。元に戻すときは消す。</summary>
    Public ReadOnly Property MovedSplitFiles As New List(Of String)()

    ''' <summary>
    ''' この受信ファイルで作った入荷予定ファイルのバックアップ。
    ''' 元に戻すときは消す（変更前と同じ内容なので、残すと世代を無駄に使う）。
    ''' 成功したときは、これらのバックアップのフォルダで古い世代を整理する。
    ''' </summary>
    Public ReadOnly Property CreatedBackups As New List(Of String)()

    ''' <summary>この受信ファイルで新しく作ったオーダー別フォルダ。元に戻すとき、中にファイルが1つも無ければ消す。</summary>
    Public ReadOnly Property CreatedFolders As New List(Of String)()

    ''' <summary>まだ何も変更していないか（元に戻す必要が無いか）。</summary>
    Public ReadOnly Property IsEmpty As Boolean
        Get
            Return PlanOriginals.Count = 0 AndAlso AddedFolders.Count = 0 AndAlso MovedSplitFiles.Count = 0 _
                AndAlso CreatedBackups.Count = 0 AndAlso CreatedFolders.Count = 0
        End Get
    End Property

    ''' <summary>この受信ファイルで行った変更を元に戻す。</summary>
    ''' <param name="ctx">実行全体の情報。今回分割ファイルを作ったフォルダを、この受信ファイルの前の状態に戻す。</param>
    ''' <returns>
    ''' 入荷予定ファイルを全部元に戻せたら True。
    ''' 1つでも戻せなかったら False（例: 入荷予定ファイルを Excel で開いたままで、上書きできなかった）。
    ''' </returns>
    Public Function Rollback(ctx As RunContext) As Boolean
        Dim ok As Boolean = True

        ' 入荷予定ファイルを変更前の中身に戻す
        ' 一時ファイルに書いてから置き換えるので、途中で失敗しても入荷予定ファイルが壊れない
        For Each kv In PlanOriginals
            Dim plan As String = kv.Key
            Dim original As Byte() = kv.Value
            Try
                If original IsNot Nothing Then
                    Dim tmp As String = plan & ".rollback.tmp"
                    File.WriteAllBytes(tmp, original)
                    File.Move(tmp, plan, True)
                ElseIf File.Exists(plan) Then
                    File.Delete(plan)   ' この受信ファイルで新しく作った入荷予定ファイル
                End If
            Catch ex As Exception
                ok = False
                Log($"[エラー] 入荷予定ファイルを元に戻せませんでした: {plan} ({ex.Message})")
            End Try
        Next

        ' 「今回分割ファイルを作ったフォルダ」から外す（エラーがあった回は完納処理をしないが、念のため正しい状態にしておく）
        For Each folder In AddedFolders
            ctx.ProcessedFolders.Remove(folder)
        Next

        ' old フォルダへ移した分割CSVは消す（次の実行で取り込み直すときに、また作られる）
        For Each moved In MovedSplitFiles
            Try
                File.Delete(moved)
            Catch
                ' 残っても取り込み直したときに _2 が付くだけ
            End Try
        Next

        ' この回のバックアップは、変更前と同じ内容なので消す（世代を無駄に使わないため）
        For Each backup In CreatedBackups
            Try
                File.Delete(backup)
            Catch
            End Try
        Next

        ' この回で新しく作ったオーダー別フォルダは、中にファイルが残っていなければ消す
        ' （残しておくと、次の実行でそのオーダーが来なかったときに【完納】が付いてしまう）
        ' old・backup などの空のサブフォルダは残っていてもよいので、ファイルがあるかだけを見る
        For Each folder In CreatedFolders
            Try
                If Directory.Exists(folder) AndAlso Not Directory.EnumerateFiles(folder, "*", SearchOption.AllDirectories).Any() Then
                    Directory.Delete(folder, True)
                    ' 消したフォルダを「このオーダーのフォルダ」として覚えていたら忘れる（同じ実行の後のファイルで作り直せるように）
                    Dim f As String = folder
                    For Each key In ctx.OrderFolders _
                            .Where(Function(kv) String.Equals(kv.Value, f, StringComparison.OrdinalIgnoreCase)) _
                            .Select(Function(kv) kv.Key).ToList()
                        ctx.OrderFolders.Remove(key)
                    Next
                End If
            Catch
                ' 消せなくても次の実行には影響しない
            End Try
        Next

        If ok AndAlso PlanOriginals.Count > 0 Then
            Log($"このファイルで変更した入荷予定ファイル {PlanOriginals.Count} 件を元に戻しました。次の実行で取り込み直します。")
        End If
        Return ok
    End Function
End Class

''' <summary>
''' 1回の実行全体（受信ファイルすべて）で共有する情報。受信ファイルをまたいで覚えておく必要があるものをまとめる。
''' </summary>
Public NotInheritable Class RunContext
    ''' <summary>
    ''' 手配情報をマージ（引数 --tehai）。受信フォルダの Excel を、受信ファイルではなく手配情報として読む。
    ''' </summary>
    ''' <remarks>
    ''' <para>受信ファイルを長い間受け取れず、入荷予定ファイルの更新が空いてしまったときに、
    ''' 手配情報（入荷予定の情報がすべてまとまっているもの）から仮の入荷予定ファイルを作るために使う。</para>
    ''' <para>通常の処理との違い</para>
    ''' <list type="bullet">
    '''   <item>出力列（OutputColumns）が Excel に無くても取り込む。無い列は分割CSV に入れない
    '''         （例: 分納回数の列が無い手配情報は、分納回数が空白 = KeyBlankValues の「1」として照合する）。
    '''         オーダー番号の列、KeyBlankValues を決めていないキー列、オーダー名の列、抽出条件の列は必要（無ければエラー）</item>
    '''   <item>入荷予定ファイルに無い行を追加するだけ。今の入荷予定ファイル（これまでの受信ファイルの中間ファイルをマージした結果）に
    '''         既にある行は、値・状態・最終更新日とも変えない（PlanMerger.Merge の addOnly。手配の後で分納になることがあり、
    '''         手配情報の値や分納回数が今の行と合わないことがあるため）</item>
    '''   <item>状態の列: 追加した行（手配情報にしか無い行）は「完納」（もう入荷して受信ファイルから消えた行のため）。ほかの行は変えない</item>
    '''   <item>フォルダ名は変えない（【完納】の付け外し、オーダー名の付け直しをしない）。無いオーダーのフォルダは作る</item>
    '''   <item>分割CSV は old ではなく old\手配 に移す。再構成（--rebuild）は old\手配 を読まないので、
    '''         再構成で手配情報が受信ファイルとして取り込まれることはない</item>
    ''' </list>
    ''' <para>実行の最初に1回だけ決める（途中で変えない）。</para>
    ''' </remarks>
    Public Property TehaiMode As Boolean

    ''' <summary>
    ''' 今回の実行で分割ファイルを作ったオーダー別フォルダ（絶対パス、末尾の \ なし）。
    ''' 最後の完納処理で、ここに無いフォルダに完納の印を付ける。
    ''' </summary>
    Public ReadOnly Property ProcessedFolders As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)

    ''' <summary>
    ''' オーダー番号 → 今回の実行で使ったオーダー別フォルダ。
    ''' 受信 Excel ごとにオーダー名が違っても、実行の途中でフォルダ名を変えないために使う
    ''' （1回の実行の中でフォルダ名が何度も変わらないように。名前は次の実行で、そのときのオーダー名に付け直す）。
    ''' </summary>
    Public ReadOnly Property OrderFolders As New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase)
End Class
