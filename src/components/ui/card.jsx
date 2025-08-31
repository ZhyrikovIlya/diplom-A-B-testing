export function Card({ children, className = "" }) {
    return (
        <div className={`rounded-2xl border border-neutral-700 bg-neutral-900 shadow-lg p-6 ${className}`}>
            {children}
        </div>
    );
}

export function CardContent({ children, className = "" }) {
    return <div className={`text-neutral-200 ${className}`}>{children}</div>;
}
