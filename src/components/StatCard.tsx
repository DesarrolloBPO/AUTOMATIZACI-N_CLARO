interface StatCardProps {
  title: string
  value: string
  description: string
}

function StatCard({
  title,
  value,
  description,
}: StatCardProps) {
  return (
    <div className="bg-white dark:bg-[#111827] border border-slate-200 dark:border-slate-800 rounded-xl p-5">
      <p className="text-sm text-slate-500 dark:text-slate-400">
        {title}
      </p>

      <p className="text-3xl font-bold text-slate-900 dark:text-white mt-2">
        {value}
      </p>

      <p className="text-xs text-slate-500 dark:text-slate-400 mt-2">
        {description}
      </p>
    </div>
  )
}

export default StatCard