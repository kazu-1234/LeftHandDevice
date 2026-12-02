// v2.5.2
// StackPanel / Grid 向けの縦ドラッグ並べ替え（MusicPlayer_Windows の曲一覧・プレイリストの並べ替えと同じロジック）
using System;
using System.Collections.Generic;
using System.Linq;
using System.Numerics;
using Microsoft.UI.Composition;
using Microsoft.UI.Dispatching;
using Microsoft.UI.Xaml;
using Microsoft.UI.Xaml.Controls;
using Microsoft.UI.Xaml.Controls.Primitives;
using Microsoft.UI.Xaml.Hosting;
using Microsoft.UI.Xaml.Input;
using Microsoft.UI.Xaml.Media;
using Windows.Foundation;

namespace LeftHandDevice
{
    /// <summary>
    /// ハンドル（☰）をつかんで項目を縦にドラッグして並べ替える。
    /// <para>
    /// 見せ方とロジックは MusicPlayer_Windows（Views/ListReorder.cs・サイドバーのプレイリスト）と同じ:
    /// - 押したまま一定距離（DragStartThreshold）動いたらドラッグを始める（クリックとの区別）。
    /// - 始めたときの各項目の位置を覚え、以後の判定はその記録だけで計算する（ずれて描かれた項目の当たり判定は使わない）。
    /// - つかんだ項目はポインターに付いて動き、ほかの項目は入る場所を空けるように上下へなめらかによける。
    /// - 並び（Children / Grid.Row）は離したときに 1 回だけ変える。ドラッグ中にずらすのは描画側（Composition）の Translation だけ。
    /// - 動かさずに離した・ポインターを失った（Esc・ほかの窓に取られたなど）ときは確定せず、元の位置へなめらかに戻す。
    /// - 上端・下端に近づくと親の ScrollViewer を自動でスクロールする。
    /// </para>
    /// </summary>
    public static class DragReorderHelper
    {
        // ───── 後で調整しそうな値（MusicPlayer の AppConfig と同じ値にそろえている） ─────

        /// <summary>押したまま、これだけ（DIP）動かしたらドラッグを始める（クリックと区別するため）。</summary>
        private const double DragStartThreshold = 8;

        /// <summary>ほかの項目がよける・離した項目が収まるアニメーションの長さ（ミリ秒）。</summary>
        private const int MoveAnimationMs = 300;

        /// <summary>ポインターがこの距離（DIP）まで ScrollViewer の上端・下端に近づいたら自動でスクロールする。</summary>
        private const double AutoScrollEdge = 48;

        /// <summary>自動スクロールの 1 回分の最大量（DIP）。端に近いほど速く、端に届くとこの量になる。</summary>
        private const double AutoScrollMaxStep = 18;

        /// <summary>自動スクロールの間隔（ミリ秒）。</summary>
        private const int AutoScrollIntervalMs = 16;

        /// <summary>ドラッグ中の項目を手前に描くための ZIndex（ほかの項目の下に隠れないように）。</summary>
        private const int DraggingZIndex = 200;

        /// <summary>ドラッグ中の項目の不透明度（今までの見た目を保つ）。ステップ行・ブロックで別の値。</summary>
        private const double GridDraggingOpacity = 0.88;
        private const double PanelDraggingOpacity = 0.92;

        /// <summary>StackPanel のブロックの高さを測れなかったとき（まだ配置されていないなど）に使う予備の高さ（DIP）。</summary>
        private const double PanelFallbackHeight = 40;

        /// <summary>固定行高の Grid 用（ステップ行など）。離したときに各行の Grid.Row を新しい並びに付け直す。</summary>
        /// <param name="itemHeight">行の高さ。位置を測れなかったときの予備にだけ使う（ふだんは実際の配置から測る）。</param>
        public static void Attach(
            FrameworkElement handle,
            FrameworkElement item,
            Grid container,
            double itemHeight,
            Action onOrderChanged)
        {
            _ = new VerticalReorder(
                handle, item, container,
                getOrder: () => container.Children
                    .OfType<FrameworkElement>()
                    .OrderBy(Grid.GetRow)
                    .ToList(),
                apply: order =>
                {
                    // ドラッグ中は行を動かさず、ここで 1 回だけ全行の行番号を付け直す
                    for (int i = 0; i < order.Count; i++)
                        Grid.SetRow(order[i], i);
                },
                onOrderChanged,
                fallbackHeight: itemHeight,
                draggingOpacity: GridDraggingOpacity);
        }

        /// <summary>
        /// 可変高 StackPanel 用（パターンのブロックなど）。離したときに Children を 1 回だけ入れ替える。
        /// 画面端付近では親 ScrollViewer を自動スクロールする。
        /// </summary>
        public static void AttachToStackPanel(
            FrameworkElement handle,
            FrameworkElement item,
            StackPanel container,
            Action onOrderChanged)
        {
            _ = new VerticalReorder(
                handle, item, container,
                getOrder: () => container.Children.OfType<FrameworkElement>().ToList(),
                apply: order =>
                {
                    // 動くのはつかんだ項目 1 つだけなので、その項目を抜いて新しい位置へ入れ直す
                    int to = order.IndexOf(item);
                    int from = container.Children.IndexOf(item);
                    if (from < 0 || to < 0 || from == to)
                        return;
                    container.Children.RemoveAt(from);
                    container.Children.Insert(Math.Clamp(to, 0, container.Children.Count), item);
                },
                onOrderChanged,
                fallbackHeight: PanelFallbackHeight,
                draggingOpacity: PanelDraggingOpacity);
        }

        public static object?[] GetOrderedTags(Grid container)
        {
            int count = container.Children.Count;
            var result = new object?[count];
            foreach (UIElement child in container.Children)
            {
                if (child is not FrameworkElement fe) continue;
                int row = Grid.GetRow(fe);
                if (row >= 0 && row < count)
                    result[row] = fe.Tag;
            }
            return result;
        }

        public static object?[] GetOrderedTags(StackPanel container)
        {
            var result = new object?[container.Children.Count];
            for (int i = 0; i < container.Children.Count; i++)
            {
                if (container.Children[i] is FrameworkElement fe)
                    result[i] = fe.Tag;
            }
            return result;
        }

        /// <summary>
        /// 1 つの項目（item）の縦ドラッグ並べ替え。ハンドルのポインターイベントに付き、項目の数だけ作られる。
        /// 並びの取得（getOrder）と反映（apply）だけを呼び出し側で変え、StackPanel と Grid で同じロジックを使う。
        /// </summary>
        private sealed class VerticalReorder
        {
            private readonly FrameworkElement _handle;
            private readonly FrameworkElement _item;
            private readonly Panel _container;
            private readonly Func<List<FrameworkElement>> _getOrder;
            private readonly Action<List<FrameworkElement>> _apply;
            private readonly Action _onOrderChanged;
            private readonly double _fallbackHeight;
            private readonly double _draggingOpacity;

            // ───── 押したときの記録 ─────
            private bool _pressed;           // 左ボタンで押している（まだドラッグは始めていない場合も含む）
            private uint _pointerId;
            private Point _pressInContainer; // 押した位置（並べ替える Panel の座標）。動いた距離とつかんだ位置に使う

            // ───── ドラッグ中の状態（始めたときに記録した値で計算する） ─────
            private bool _active;
            private List<FrameworkElement> _order = new(); // 始めたときの並び
            private List<FrameworkElement> _rest = new();  // つかんだ項目を抜いた並び
            private double[] _tops = Array.Empty<double>(); // 始めたときの各項目の上端（Panel の中の Y）
            private double[] _heights = Array.Empty<double>();
            private double _spacing;   // 項目の間のすき間（StackPanel.Spacing。Grid の行なら 0）
            private int _from;         // つかんだ項目の元の番号
            private int _insert;       // 今のポインターで入る番号（新しい並びでの、つかんだ項目の番号）
            private double _grabY;     // つかんだ位置（項目の上端からポインターまでの Y）
            private double _pointerY;  // 最後のポインターの位置（Panel の中の Y）

            /// <summary>今ずらしている量（項目ごと）。目標が変わった項目だけ動かし直すため。</summary>
            private readonly Dictionary<UIElement, double> _applied = new();

            // ───── 自動スクロール ─────
            private ScrollViewer? _viewer;
            private double? _pointerInViewer; // ポインターの位置（ScrollViewer の表示範囲の中の Y）
            private DispatcherQueueTimer? _scrollTimer;

            public VerticalReorder(
                FrameworkElement handle,
                FrameworkElement item,
                Panel container,
                Func<List<FrameworkElement>> getOrder,
                Action<List<FrameworkElement>> apply,
                Action onOrderChanged,
                double fallbackHeight,
                double draggingOpacity)
            {
                _handle = handle;
                _item = item;
                _container = container;
                _getOrder = getOrder;
                _apply = apply;
                _onOrderChanged = onOrderChanged;
                _fallbackHeight = fallbackHeight;
                _draggingOpacity = draggingOpacity;

                handle.PointerPressed += OnPointerPressed;
                handle.PointerMoved += OnPointerMoved;
                handle.PointerReleased += OnPointerReleased;
                // ポインターを失った（Esc・ほかの窓・一覧の作り直しで項目が外れたなど）ときは確定せずに元へ戻す。
                // 以前はここでも並びを確定していたため、意図しない並べ替えが起きることがあった
                handle.PointerCaptureLost += (_, _) => End(commit: false);
                handle.PointerCanceled += (_, e) =>
                {
                    if (e.Pointer.PointerId != _pointerId) return;
                    try { _handle.ReleasePointerCapture(e.Pointer); } catch { }
                    End(commit: false);
                    e.Handled = true;
                };
            }

            /// <summary>左ボタンで押したら、ポインターを捕まえて押した位置を覚える（まだドラッグは始めない）。</summary>
            private void OnPointerPressed(object sender, PointerRoutedEventArgs e)
            {
                if (!e.GetCurrentPoint(_handle).Properties.IsLeftButtonPressed || _pressed)
                    return;
                if (!ReferenceEquals(_item.Parent, _container))
                    return;
                _pressed = true;
                _active = false;
                _pointerId = e.Pointer.PointerId;
                _pressInContainer = e.GetCurrentPoint(_container).Position;
                _handle.CapturePointer(e.Pointer);
                e.Handled = true;
            }

            /// <summary>押したまま DragStartThreshold 以上動いたらドラッグを始め、以後はポインターに合わせて見た目を更新する。</summary>
            private void OnPointerMoved(object sender, PointerRoutedEventArgs e)
            {
                if (!_pressed || e.Pointer.PointerId != _pointerId)
                    return;
                Point p = e.GetCurrentPoint(_container).Position;
                e.Handled = true;

                if (!_active)
                {
                    double dx = p.X - _pressInContainer.X, dy = p.Y - _pressInContainer.Y;
                    if (Math.Sqrt(dx * dx + dy * dy) < DragStartThreshold)
                        return;
                    if (!Prepare())
                    {
                        // 位置を測れないときはドラッグしない（押していない状態に戻す）
                        try { _handle.ReleasePointerCapture(e.Pointer); } catch { }
                        _pressed = false;
                        return;
                    }
                }

                // ドラッグ中に一覧が作り直された（件数が変わった・項目が外れた）ら、計算の前提が崩れるのでやめて元に戻す
                if (!StillSameOrder())
                {
                    try { _handle.ReleasePointerCapture(e.Pointer); } catch { }
                    End(commit: false);
                    return;
                }

                UpdatePreview(p.Y);
                if (_viewer != null)
                {
                    _pointerInViewer = ViewportY(e);
                    UpdateAutoScroll();
                }
            }

            private void OnPointerReleased(object sender, PointerRoutedEventArgs e)
            {
                if (!_pressed || e.Pointer.PointerId != _pointerId)
                    return;
                if (_active)
                    _pointerY = e.GetCurrentPoint(_container).Position.Y;
                // 先に「離した」と確定させてから捕捉を外す（外したときの PointerCaptureLost で取り消されないように）
                End(commit: true);
                try { _handle.ReleasePointerCapture(e.Pointer); } catch { }
                e.Handled = true;
            }

            /// <summary>ドラッグを始める前の準備: 並び・各項目の位置・つかんだ位置を覚える。準備できなければ false。</summary>
            private bool Prepare()
            {
                _order = _getOrder();
                _from = _order.IndexOf(_item);
                if (_from < 0 || _order.Count == 0)
                    return false;

                // 各項目の配置（レイアウト上の位置。Translation やドラッグ中のずれは含まない）
                _tops = new double[_order.Count];
                _heights = new double[_order.Count];
                for (int i = 0; i < _order.Count; i++)
                {
                    Rect slot = LayoutInformation.GetLayoutSlot(_order[i]);
                    _tops[i] = slot.Y;
                    _heights[i] = slot.Height >= 1 ? slot.Height : _fallbackHeight;
                }
                // 項目の間のすき間は、隣り合う 2 つの位置の差から求める（どの間も同じ幅）
                _spacing = _order.Count >= 2 ? Math.Max(0, _tops[1] - (_tops[0] + _heights[0])) : 0;

                _rest = _order.Where(x => !ReferenceEquals(x, _item)).ToList();
                _grabY = _pressInContainer.Y - _tops[_from];
                _pointerY = _pressInContainer.Y;
                _insert = _from;
                _applied.Clear();

                _viewer = FindAncestor<ScrollViewer>(_container);
                _pointerInViewer = null;
                EnsureVerticalScrollEnabled();

                Canvas.SetZIndex(_item, DraggingZIndex);
                _item.Opacity = _draggingOpacity;
                _active = true;
                return true;
            }

            private bool StillSameOrder()
            {
                if (!ReferenceEquals(_item.Parent, _container))
                    return false;
                var now = _getOrder();
                return now.Count == _order.Count && now.SequenceEqual(_order);
            }

            /// <summary>
            /// つかんだ項目を insert 番目に入れた並びでの、各項目の上端（新しい並びの順）。
            /// 項目の高さはそれぞれ違ってよい（StackPanel のブロック）。
            /// </summary>
            private List<double> TopsWhenInsertedAt(int insert)
            {
                var tops = new List<double>(_order.Count);
                double y = _tops[0];
                for (int i = 0; i < _order.Count; i++)
                {
                    FrameworkElement e = i == insert ? _item : _rest[i < insert ? i : i - 1];
                    tops.Add(y);
                    y += HeightOf(e) + _spacing;
                }
                return tops;
            }

            private double HeightOf(FrameworkElement e) => _heights[_order.IndexOf(e)];

            /// <summary>ポインターの位置（Panel の中の Y）から入る位置を決め、ほかの項目をずらし、つかんだ項目をポインターに付ける。</summary>
            private void UpdatePreview(double pointerY)
            {
                _pointerY = pointerY;
                // つかんだ項目の上端が、どの入る位置での上端に一番近いかで入る位置を決める
                // （MusicPlayer の「行の上端に一番近い行の位置」を、高さの違う項目にも使えるようにしたもの）
                double draggedTop = pointerY - _grabY;
                int best = _insert;
                double bestDistance = double.MaxValue;
                for (int k = 0; k < _order.Count; k++)
                {
                    double d = Math.Abs(TopsWhenInsertedAt(k)[k] - draggedTop);
                    if (d < bestDistance)
                    {
                        bestDistance = d;
                        best = k;
                    }
                }
                _insert = best;

                // ほかの項目: 新しい並びでの位置へ、目標が変わったものだけなめらかに動かす
                var tops = TopsWhenInsertedAt(_insert);
                for (int i = 0; i < _order.Count; i++)
                {
                    FrameworkElement e = i == _insert ? _item : _rest[i < _insert ? i : i - 1];
                    if (ReferenceEquals(e, _item))
                        continue;
                    SetShift(e, tops[i] - _tops[_order.IndexOf(e)], animate: true);
                }
                // つかんだ項目: つかんだ位置がポインターに来るよう、その場で縦に動かす（横は動かさない）
                SetShift(_item, draggedTop - _tops[_from], animate: false);
            }

            private void SetShift(UIElement element, double y, bool animate)
            {
                if (_applied.TryGetValue(element, out double last) && Math.Abs(last - y) < 0.01)
                    return;
                _applied[element] = y;
                Shift(element, y, animate);
            }

            /// <summary>ドラッグの終わり。commit のとき、動いていれば並びを 1 回だけ変える。そうでなければ元の見た目へ戻す。</summary>
            private void End(bool commit)
            {
                if (!_pressed)
                    return;
                _pressed = false;
                StopAutoScroll();
                if (!_active)
                    return; // しきい値まで動かずに離した（クリックだけ）: 何もしない
                _active = false;
                _item.Opacity = 1.0;

                if (commit && StillSameOrder())
                    UpdatePreview(_pointerY);
                if (!commit || _insert == _from || !StillSameOrder())
                {
                    // 動かさずに離した・取り消した: すべての項目を元の位置へなめらかに戻す
                    foreach (var e in _order)
                        Shift(e, 0, animate: true);
                    ResetZIndexLater(_item);
                    _applied.Clear();
                    return;
                }

                var newOrder = new List<FrameworkElement>(_rest);
                newOrder.Insert(_insert, _item);

                // 並びを変えたときにスクロール位置がずれたら、ずらして見せていた位置とそろえるためにその場で戻す
                double offset = _viewer?.VerticalOffset ?? 0;
                _apply(newOrder);
                _container.UpdateLayout();
                if (_viewer != null && Math.Abs(_viewer.VerticalOffset - offset) > 0.5)
                {
                    _viewer.ChangeView(null, offset, null, disableAnimation: true);
                    _container.UpdateLayout();
                }

                // 新しい配置は、ずらして見せていた位置と同じなので、ずらした分をその場で消す（見た目は動かない）
                foreach (var e in _order)
                    Shift(e, 0, animate: false);
                // つかんでいた項目は、離した位置（ポインターに付いていた位置）から入る場所へなめらかに収める
                double releasedTop = _pointerY - _grabY;
                Shift(_item, releasedTop - LayoutInformation.GetLayoutSlot(_item).Y, animate: false);
                Shift(_item, 0, animate: true);
                ResetZIndexLater(_item);
                _applied.Clear();

                _container.DispatcherQueue.TryEnqueue(DispatcherQueuePriority.Normal, () =>
                {
                    try { _onOrderChanged(); }
                    catch (Exception ex) { System.Diagnostics.Debug.WriteLine(ex); }
                });
            }

            /// <summary>収まるアニメーションが終わってから手前に描くのをやめる（途中でほかの項目の下に隠れないように）。</summary>
            private void ResetZIndexLater(UIElement element)
            {
                var timer = _container.DispatcherQueue.CreateTimer();
                timer.Interval = TimeSpan.FromMilliseconds(MoveAnimationMs);
                timer.IsRepeating = false;
                timer.Tick += (t, _) =>
                {
                    t.Stop();
                    // 次のドラッグがもう始まっていたら、その項目の ZIndex は触らない
                    if (!(_active && ReferenceEquals(element, _item)))
                        Canvas.SetZIndex(element, 0);
                };
                timer.Start();
            }

            // ───── 自動スクロール ─────

            /// <summary>
            /// ポインターの ScrollViewer 表示範囲の中の Y。
            /// GetCurrentPoint(viewer) は環境によってずれることがあるため、ウィンドウの中身を基準に変換して求める。
            /// </summary>
            private double ViewportY(PointerRoutedEventArgs e)
            {
                if (_viewer == null)
                    return 0;
                if (_viewer.XamlRoot?.Content is UIElement root)
                {
                    try
                    {
                        Point pointerInRoot = e.GetCurrentPoint(root).Position;
                        Point viewerOrigin = _viewer.TransformToVisual(root).TransformPoint(new Point(0, 0));
                        return pointerInRoot.Y - viewerOrigin.Y;
                    }
                    catch
                    {
                        // 変換できないときは下の方法で求める
                    }
                }
                return e.GetCurrentPoint(_viewer).Position.Y;
            }

            /// <summary>PageScrollHost が縦スクロールを止めていても、中身があふれていれば有効にする（自動スクロールのため）。</summary>
            private void EnsureVerticalScrollEnabled()
            {
                if (_viewer == null)
                    return;
                double viewportH = _viewer.ViewportHeight >= 1 ? _viewer.ViewportHeight : _viewer.ActualHeight;
                if (viewportH < 1 || _viewer.ExtentHeight <= viewportH + 0.5)
                    return;
                if (FindAncestor<WinUiShared.PageScrollHost>(_container) is { } host)
                {
                    host.EnsureVerticalScrollEnabled();
                    return;
                }
                if (_viewer.VerticalScrollMode == ScrollMode.Disabled)
                {
                    _viewer.VerticalScrollMode = ScrollMode.Enabled;
                    _viewer.VerticalScrollBarVisibility = ScrollBarVisibility.Auto;
                }
            }

            private double MaxOffset(ScrollViewer viewer) =>
                Math.Max(viewer.ScrollableHeight, viewer.ExtentHeight - viewer.ViewportHeight);

            /// <summary>今のポインターの位置での 1 回分のスクロール量（上は負、下は正、端から遠ければ 0）。端に近いほど速い。</summary>
            private double ScrollStep()
            {
                if (_pointerInViewer is not double y || _viewer is not ScrollViewer viewer)
                    return 0;
                double bottom = viewer.ViewportHeight >= 1 ? viewer.ViewportHeight : viewer.ActualHeight;
                if (y < AutoScrollEdge && viewer.VerticalOffset > 0)
                    return -AutoScrollMaxStep * (AutoScrollEdge - Math.Max(y, 0)) / AutoScrollEdge;
                if (y > bottom - AutoScrollEdge && viewer.VerticalOffset < MaxOffset(viewer))
                    return AutoScrollMaxStep * (Math.Min(y, bottom) - (bottom - AutoScrollEdge)) / AutoScrollEdge;
                return 0;
            }

            /// <summary>ポインターが端の近くにあれば自動スクロールを動かす（離れたら止める）。</summary>
            private void UpdateAutoScroll()
            {
                if (ScrollStep() == 0)
                {
                    _scrollTimer?.Stop();
                    return;
                }
                if (_scrollTimer == null)
                {
                    _scrollTimer = _container.DispatcherQueue.CreateTimer();
                    _scrollTimer.Interval = TimeSpan.FromMilliseconds(AutoScrollIntervalMs);
                    _scrollTimer.Tick += (_, _) => ScrollTick();
                }
                if (!_scrollTimer.IsRunning)
                    _scrollTimer.Start();
            }

            private void ScrollTick()
            {
                double step = ScrollStep();
                if (!_active || step == 0 || _viewer is not ScrollViewer viewer || _pointerInViewer is not double y)
                {
                    _scrollTimer?.Stop();
                    return;
                }
                EnsureVerticalScrollEnabled();
                viewer.ChangeView(null, Math.Clamp(viewer.VerticalOffset + step, 0, MaxOffset(viewer)), null, disableAnimation: true);
                viewer.UpdateLayout();
                // スクロールで中身が動いたので、同じポインターの位置を Panel の座標へ直して入る位置を決め直す
                try
                {
                    UpdatePreview(viewer.TransformToVisual(_container).TransformPoint(new Point(0, y)).Y);
                }
                catch
                {
                    _scrollTimer?.Stop();
                }
            }

            private void StopAutoScroll()
            {
                _scrollTimer?.Stop();
                _pointerInViewer = null;
            }

            private static T? FindAncestor<T>(DependencyObject start) where T : DependencyObject
            {
                for (var d = VisualTreeHelper.GetParent(start); d != null; d = VisualTreeHelper.GetParent(d))
                {
                    if (d is T found)
                        return found;
                }
                return null;
            }
        }

        /// <summary>
        /// 要素を縦に y だけずらして描く（レイアウトは変えない）。animate のときは今の位置からなめらかに、そうでなければその場で決める。
        /// 描画側（Composition）の Translation を使う（MusicPlayer の ListReorder.Shift と同じ）。
        /// </summary>
        private static void Shift(UIElement element, double y, bool animate)
        {
            // Translation を使うには、要素ごとに一度だけ有効にしておく必要がある
            ElementCompositionPreview.SetIsTranslationEnabled(element, true);
            Visual visual = ElementCompositionPreview.GetElementVisual(element);
            var value = new Vector3(0, (float)y, 0);
            if (!animate)
            {
                visual.StopAnimation("Translation");
                visual.Properties.InsertVector3("Translation", value);
                return;
            }
            Compositor compositor = visual.Compositor;
            // 「ゆっくり止まる」曲線（MusicPlayer の再生キュー・プレイリストの移動と同じ）
            var easing = compositor.CreateCubicBezierEasingFunction(new Vector2(0.1f, 0.9f), new Vector2(0.2f, 1f));
            var move = compositor.CreateVector3KeyFrameAnimation();
            // 動いている途中で目標が変わっても、その時点の位置から続けて動く
            move.InsertExpressionKeyFrame(0f, "this.StartingValue");
            move.InsertKeyFrame(1f, value, easing);
            move.Duration = TimeSpan.FromMilliseconds(MoveAnimationMs);
            visual.StartAnimation("Translation", move);
        }
    }
}
