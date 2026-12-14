using System;
using System.Runtime.CompilerServices;
using System.Threading;

namespace Chexcel.Formula
{
    /// <summary>
    /// Guards against stack overflow on deeply nested formulas. Excel accepts formulas with over a thousand nested
    /// operators, and a chain like =A1+A2+…+A2000 makes a tree two thousand levels deep. Excel runs commands on a
    /// 1 MB stack, and a stack overflow ends the Excel process without any chance to recover.
    /// <see cref="Check"/> turns that into an <see cref="InsufficientExecutionStackException"/>; <see cref="Run{T}"/>
    /// retries pure work (no Excel calls) on a thread with a much larger stack.
    /// </summary>
    public static class Deep
    {
        private const int BigStack = 256 * 1024 * 1024;

        /// <summary>Call at the start of every function that recurses over a formula.</summary>
        public static void Check() => RuntimeHelpers.EnsureSufficientExecutionStack();

        /// <summary>
        /// Runs <paramref name="work"/>; if it runs out of stack, runs it again on a large-stack thread.
        /// Only for work that touches no Excel objects and has no side effects a second attempt would repeat.
        /// </summary>
        public static T Run<T>(Func<T> work)
        {
            try { return work(); }
            catch (InsufficientExecutionStackException) { return OnBigStack(work); }
        }

        public static T OnBigStack<T>(Func<T> work)
        {
            T result = default(T);
            Exception error = null;
            var t = new Thread(() => { try { result = work(); } catch (Exception ex) { error = ex; } }, BigStack)
            {
                IsBackground = true, Name = "Chexcel deep formula",
            };
            t.Start();
            t.Join();
            if (error != null) throw new InvalidOperationException("Formula too deeply nested: " + error.Message, error);
            return result;
        }
    }
}
