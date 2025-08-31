export function Input({ className = "", ...props }) {
    return (
        <input
            {...props}
            className={`w-full px-4 py-2 rounded-xl border border-neutral-600 bg-neutral-800 text-white placeholder-neutral-400 focus:outline-none focus:ring-2 focus:ring-blue-500 ${className}`}
        />
    );
}
