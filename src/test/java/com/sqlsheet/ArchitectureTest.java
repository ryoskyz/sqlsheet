/*
 * Copyright 2026 sqlsheet contributors
 *
 * Licensed under the Apache License, Version 2.0 (the "License"); you may not use this file except
 * in compliance with the License. You may obtain a copy of the License at
 *
 * http://www.apache.org/licenses/LICENSE-2.0
 *
 * Unless required by applicable law or agreed to in writing, software distributed under the License
 * is distributed on an "AS IS" BASIS, WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express
 * or implied. See the License for the specific language governing permissions and limitations under
 * the License.
 */
package com.sqlsheet;

import static com.tngtech.archunit.lang.syntax.ArchRuleDefinition.classes;
import static com.tngtech.archunit.lang.syntax.ArchRuleDefinition.noClasses;

import com.tngtech.archunit.core.domain.JavaClasses;
import com.tngtech.archunit.core.importer.ClassFileImporter;
import com.tngtech.archunit.core.importer.ImportOption;
import com.tngtech.archunit.library.GeneralCodingRules;
import org.junit.jupiter.api.BeforeAll;
import org.junit.jupiter.api.Test;

/**
 * Verifies package layering and basic coding architecture rules using ArchUnit.
 */
class ArchitectureTest {

    private static JavaClasses importedClasses;

    @BeforeAll
    static void importProductionClasses() {
        importedClasses =
                new ClassFileImporter()
                        .withImportOption(ImportOption.Predefined.DO_NOT_INCLUDE_TESTS)
                        .importPackages("com.sqlsheet", "com.googlecode.sqlsheet", "net.pcal.sqlsheet");
    }

    @Test
    void utilPackageShouldNotDependOnDriverOrParserOrStream() {
        noClasses()
                .that()
                .resideInAPackage("com.sqlsheet.util..")
                .should()
                .dependOnClassesThat()
                .resideInAnyPackage(
                        "com.sqlsheet",
                        "com.sqlsheet.parser..",
                        "com.sqlsheet.stream..",
                        "com.googlecode.sqlsheet..",
                        "net.pcal.sqlsheet..")
                .check(importedClasses);
    }

    @Test
    void parserPackageShouldNotDependOnDriverOrStream() {
        noClasses()
                .that()
                .resideInAPackage("com.sqlsheet.parser..")
                .should()
                .dependOnClassesThat()
                .resideInAnyPackage(
                        "com.sqlsheet",
                        "com.sqlsheet.stream..",
                        "com.googlecode.sqlsheet..",
                        "net.pcal.sqlsheet..")
                .check(importedClasses);
    }

    @Test
    void mainPackageShouldNotDependOnDeprecatedAliases() {
        noClasses()
                .that()
                .resideInAPackage("com.sqlsheet..")
                .should()
                .dependOnClassesThat()
                .resideInAnyPackage("com.googlecode.sqlsheet..", "net.pcal.sqlsheet..")
                .check(importedClasses);
    }

    @Test
    void legacyAliasClassesShouldBeDeprecated() {
        classes()
                .that()
                .resideInAnyPackage("com.googlecode.sqlsheet..", "net.pcal.sqlsheet..")
                .should()
                .beAnnotatedWith(Deprecated.class)
                .check(importedClasses);
    }

    @Test
    void productionClassesShouldNotAccessStandardStreamsOrThrowGenericExceptions() {
        GeneralCodingRules.NO_CLASSES_SHOULD_ACCESS_STANDARD_STREAMS.check(importedClasses);
    }
}
