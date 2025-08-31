export function Button({ children, className = "", ...props }) {
    return (
        <button
            {...props}
            className={`px-5 py-2.5 rounded-xl bg-blue-600 hover:bg-blue-700 text-white font-semibold shadow transition-all ${className}`}
        >
            {children}
        </button>
    );
}
