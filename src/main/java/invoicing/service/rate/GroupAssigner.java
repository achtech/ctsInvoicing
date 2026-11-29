package invoicing.service.rate;

import invoicing.Helper.SettingsFile;
import invoicing.Helper.ReferenceData;

import java.math.BigDecimal;
import java.util.ArrayList;
import java.util.Collections;
import java.util.HashMap;
import java.util.LinkedHashMap;
import java.util.LinkedHashSet;
import java.util.List;
import java.util.Map;
import java.util.Set;
import java.util.function.Consumer;

/**
 * Gives every Rate line its Group ID. The invoiced rate always wins over the Teams sheet.
 *
 * - Tool/expense lines: "Tools".
 * - Lines with an employee number (decided once per employee, from the first line of that employee):
 *   - employee in the Teams sheet and its group has the invoiced rate: that group;
 *   - employee in the Teams sheet but its group has another rate: the group with the invoiced rate
 *     (if several groups share that rate, the one of the same family, e.g. APP-DEV-6 → APP-DEV-7; otherwise
 *     the user is asked). The Teams sheet is then updated;
 *   - employee not in the Teams sheet: the only group with the invoiced rate, or the user is asked when several
 *     groups share it (or none has it); the employee is added to the Teams sheet.
 *   All the questions are asked at once, through {@link GroupChooser}.
 *   Changes are collected in {@link #getTeamChanges()} so they can be saved to Settings.xlsx.
 * - Adjustment lines (no employee number): the employee is found from the name at the start of column B
 *   ("Hamza El Kessire (14.01€): Oncall Oct'26"). If no single employee matches, the group comes from the rate.
 */
public class GroupAssigner {

    /** An employee whose Group ID can't be decided automatically. */
    public static final class GroupQuestion {
        public final String employeeNumber;
        public final String employeeName;
        public final BigDecimal rate;
        /** Group in the Teams sheet whose rate differs from the invoiced rate, or null for a new employee. */
        public final String currentGroup;
        /** Groups with the invoiced rate; empty when no group has it. */
        public final List<String> suggestedGroups;
        public final List<String> allGroups;

        GroupQuestion(String employeeNumber, String employeeName, BigDecimal rate, String currentGroup,
                      List<String> suggestedGroups, List<String> allGroups) {
            this.employeeNumber = employeeNumber;
            this.employeeName = employeeName;
            this.rate = rate;
            this.currentGroup = currentGroup;
            this.suggestedGroups = Collections.unmodifiableList(suggestedGroups);
            this.allGroups = Collections.unmodifiableList(allGroups);
        }
    }

    /** Asks all the questions at once; returns employee number → chosen Group ID (missing = not chosen). */
    public interface GroupChooser {
        Map<String, String> chooseGroups(List<GroupQuestion> questions);
    }

    private final ReferenceData referenceData;
    private final GroupChooser chooser;
    private final Consumer<String> log;
    private final Map<String, SettingsFile.TeamMember> teamChanges = new LinkedHashMap<>();
    private final Map<String, String> groupByEmployeeThisRun = new HashMap<>();

    public GroupAssigner(ReferenceData referenceData, GroupChooser chooser, Consumer<String> log) {
        this.referenceData = referenceData;
        this.chooser = chooser;
        this.log = log;
    }

    public void assign(List<InputRowProcessor.RateLine> lines) {
        // Known names: Teams sheet, then the employee rows of the input files.
        Map<String, String> nameByEmployee = referenceData.getEmployeeNames();
        for (InputRowProcessor.RateLine line : lines) {
            if (!line.getEmployeeNumber().isEmpty() && !line.getLabel().isEmpty()) {
                nameByEmployee.put(line.getEmployeeNumber(), line.getLabel());
            }
        }

        // 1. Decide every employee that can be decided automatically, collect the others.
        List<GroupQuestion> questions = new ArrayList<>();
        for (InputRowProcessor.RateLine line : lines) {
            String employee = line.getEmployeeNumber();
            if (line.isTool() || employee.isEmpty() || groupByEmployeeThisRun.containsKey(employee)
                    || containsQuestion(questions, employee)) {
                continue;
            }
            GroupQuestion question = decideOrAsk(line);
            if (question != null) {
                questions.add(question);
            }
        }

        // 2. Ask all the open questions at once.
        if (!questions.isEmpty()) {
            Map<String, String> answers = chooser == null ? Map.of() : chooser.chooseGroups(questions);
            for (GroupQuestion q : questions) {
                String chosen = ReferenceData.normalizeGroupId(answers == null ? null : answers.get(q.employeeNumber));
                applyAnswer(q, chosen);
            }
        }

        // 3. Employee lines get their employee's group.
        for (InputRowProcessor.RateLine line : lines) {
            if (line.isTool()) {
                line.setGroupId(OutputWriter.TOOLS_GROUP);
            } else if (!line.getEmployeeNumber().isEmpty()) {
                String group = groupByEmployeeThisRun.getOrDefault(line.getEmployeeNumber(), "");
                BigDecimal groupRate = referenceData.getRateByGroup(group);
                if (groupRate != null && groupRate.compareTo(line.getRate()) != 0) {
                    log.accept("  - Rate Warning: " + line.getLabel() + " (" + line.getEmployeeNumber()
                            + ") also appears at rate " + line.getRate().toPlainString() + "; counted under " + group + ".");
                }
                line.setGroupId(group);
            }
        }

        // 4. Adjustment lines.
        Map<BigDecimal, Set<String>> usedGroupsByRate = new LinkedHashMap<>();
        for (InputRowProcessor.RateLine line : lines) {
            if (!line.isTool() && !line.getGroupId().isEmpty()) {
                usedGroupsByRate.computeIfAbsent(line.getRate(), r -> new LinkedHashSet<>()).add(line.getGroupId());
            }
        }
        for (InputRowProcessor.RateLine line : lines) {
            if (line.isTool() || !line.getEmployeeNumber().isEmpty()) {
                continue;
            }
            String employee = findEmployeeByName(nameFromLabel(line.getLabel()), nameByEmployee);
            String group = null;
            if (employee != null) {
                group = groupByEmployeeThisRun.get(employee);
                if (group == null) {
                    group = referenceData.getGroupByEmployee(employee);
                }
                BigDecimal groupRate = group == null ? null : referenceData.getRateByGroup(group);
                if (groupRate != null && groupRate.compareTo(line.getRate()) != 0) {
                    // The invoiced rate wins: an adjustment at another rate goes to that rate's group.
                    group = null;
                }
            }
            if (group == null || group.isEmpty()) {
                group = groupFromRate(line, usedGroupsByRate);
            }
            line.setGroupId(group);
        }
    }

    /** Employees added to or changed in the Teams sheet during this run; to be saved in Settings.xlsx. */
    public List<SettingsFile.TeamMember> getTeamChanges() {
        return new ArrayList<>(teamChanges.values());
    }

    private static boolean containsQuestion(List<GroupQuestion> questions, String employee) {
        for (GroupQuestion q : questions) {
            if (q.employeeNumber.equals(employee)) {
                return true;
            }
        }
        return false;
    }

    /** Decides the employee's group when possible (stored in groupByEmployeeThisRun), otherwise returns the question. */
    private GroupQuestion decideOrAsk(InputRowProcessor.RateLine line) {
        String employee = line.getEmployeeNumber();
        BigDecimal rate = line.getRate();
        List<String> candidates = referenceData.getGroupsByRate(rate);
        String teamsGroup = referenceData.getGroupByEmployee(employee);

        if (teamsGroup == null) {
            if (candidates.size() == 1) {
                String group = candidates.get(0);
                recordChange(employee, line.getLabel(), group);
                groupByEmployeeThisRun.put(employee, group);
                log.accept("  - Rate: new employee " + employee + " (" + line.getLabel() + ") added to Teams as " + group
                        + " (only group with rate " + rate.toPlainString() + ")");
                return null;
            }
            return new GroupQuestion(employee, line.getLabel(), rate, null, candidates, referenceData.getAllGroups());
        }

        BigDecimal teamsRate = referenceData.getRateByGroup(teamsGroup);
        if (teamsRate == null || teamsRate.compareTo(rate) == 0) {
            groupByEmployeeThisRun.put(employee, teamsGroup);
            return null;
        }
        String picked = pickSameFamily(candidates, teamsGroup);
        if (picked != null) {
            recordChange(employee, line.getLabel(), picked);
            groupByEmployeeThisRun.put(employee, picked);
            log.accept("  - Rate: " + line.getLabel() + " (" + employee + ") invoiced at " + rate.toPlainString()
                    + ": Teams group changed from " + teamsGroup + " to " + picked);
            return null;
        }
        return new GroupQuestion(employee, line.getLabel(), rate, teamsGroup, candidates, referenceData.getAllGroups());
    }

    private void applyAnswer(GroupQuestion q, String chosen) {
        String result;
        if (!chosen.isEmpty()) {
            result = chosen;
            recordChange(q.employeeNumber, q.employeeName, chosen);
            if (q.currentGroup == null) {
                log.accept("  - Rate: new employee " + q.employeeNumber + " (" + q.employeeName + ") added to Teams as " + chosen);
            } else {
                log.accept("  - Rate: " + q.employeeName + " (" + q.employeeNumber + ") invoiced at " + q.rate.toPlainString()
                        + ": Teams group changed from " + q.currentGroup + " to " + chosen);
            }
        } else if (q.currentGroup == null) {
            result = q.suggestedGroups.isEmpty() ? "" : q.suggestedGroups.get(0);
            log.accept("  - Rate Warning: no group chosen for new employee " + q.employeeNumber + " (" + q.employeeName + ")"
                    + (result.isEmpty() ? "; left without group." : "; using " + result + " for this run only."));
        } else {
            result = q.currentGroup;
            log.accept("  - Rate Warning: " + q.employeeName + " (" + q.employeeNumber + ") is invoiced at "
                    + q.rate.toPlainString() + " but no new group was chosen; kept " + q.currentGroup + ".");
        }
        groupByEmployeeThisRun.put(q.employeeNumber, result);
    }

    private void recordChange(String employee, String name, String group) {
        referenceData.putTeamMember(employee, name, group);
        teamChanges.put(employee, new SettingsFile.TeamMember(employee, name, group));
    }

    /** The only candidate, or the only candidate of the same family ("APP-DEV-6" → "APP-DEV-7"); otherwise null. */
    private static String pickSameFamily(List<String> candidates, String previousGroup) {
        if (candidates.size() == 1) {
            return candidates.get(0);
        }
        String family = family(previousGroup);
        String match = null;
        for (String candidate : candidates) {
            if (family(candidate).equals(family)) {
                if (match != null) {
                    return null;
                }
                match = candidate;
            }
        }
        return match;
    }

    /** "APP-DEV-7" → "APP-DEV". */
    private static String family(String group) {
        int idx = group.lastIndexOf('-');
        return idx > 0 ? group.substring(0, idx) : group;
    }

    private String groupFromRate(InputRowProcessor.RateLine line, Map<BigDecimal, Set<String>> usedGroupsByRate) {
        List<String> candidates = referenceData.getGroupsByRate(line.getRate());
        if (candidates.size() == 1) {
            return candidates.get(0);
        }
        Set<String> used = usedGroupsByRate.getOrDefault(line.getRate(), Set.of());
        List<String> usedCandidates = new ArrayList<>();
        for (String group : used) {
            if (candidates.isEmpty() || candidates.contains(group)) {
                usedCandidates.add(group);
            }
        }
        if (usedCandidates.size() == 1) {
            return usedCandidates.get(0);
        }
        String fallback = candidates.isEmpty() ? "" : candidates.get(0);
        if (candidates.size() > 1) {
            log.accept("  - Rate Warning: '" + line.getLabel() + "' (rate " + line.getRate().toPlainString()
                    + ") matches no single employee; rate is shared by " + candidates + ", using " + fallback);
        }
        return fallback;
    }

    /** "Hamza El Kessire (14.01€): Oncall Oct'26" → "Hamza El Kessire". */
    static String nameFromLabel(String label) {
        int end = label.length();
        for (char stop : new char[]{'(', ':'}) {
            int idx = label.indexOf(stop);
            if (idx >= 0 && idx < end) {
                end = idx;
            }
        }
        return label.substring(0, end).trim();
    }

    /** Employee whose full name equals the name or starts with it ("Abderrahman" → "Abderrahmane El Hafidi"); null if none or several. */
    private static String findEmployeeByName(String name, Map<String, String> nameByEmployee) {
        String wanted = ReferenceData.normalizeName(name);
        if (wanted.length() < 3) {
            return null;
        }
        String exact = null;
        Set<String> prefixMatches = new LinkedHashSet<>();
        for (Map.Entry<String, String> entry : nameByEmployee.entrySet()) {
            String full = ReferenceData.normalizeName(entry.getValue());
            if (full.equals(wanted)) {
                if (exact != null && !exact.equals(entry.getKey())) {
                    return null;
                }
                exact = entry.getKey();
            } else if (full.startsWith(wanted)) {
                prefixMatches.add(entry.getKey());
            }
        }
        if (exact != null) {
            return exact;
        }
        return prefixMatches.size() == 1 ? prefixMatches.iterator().next() : null;
    }
}
