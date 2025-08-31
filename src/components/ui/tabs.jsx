import React, { useState, createContext, useContext } from "react";

const TabsContext = createContext();

export function Tabs({ children, defaultValue }) {
    const [active, setActive] = useState(defaultValue);

    return (
        <TabsContext.Provider value={{ active, setActive }}>
            {children}
        </TabsContext.Provider>
    );
}

export function TabsList({ children }) {
    return <div className="flex gap-3 mb-4">{children}</div>;
}

export function TabsTrigger({ value, children }) {
    const { active, setActive } = useContext(TabsContext);
    const isActive = active === value;

    return (
        <button
            onClick={() => setActive(value)}
            className={`px-5 py-2 rounded-xl font-medium transition-all ${
                isActive
                    ? "bg-blue-600 text-white shadow"
                    : "bg-neutral-800 text-neutral-300 hover:bg-neutral-700"
            }`}
        >
            {children}
        </button>
    );
}

export function TabsContent({ value, children }) {
    const { active } = useContext(TabsContext);
    if (active !== value) return null;
    return <div>{children}</div>;
}
