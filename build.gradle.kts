plugins {
    id("java")
    id("org.jetbrains.intellij.platform") version "2.6.0"
}

group = "com.csuftt"
version = "0.1.9"

providers.gradleProperty("buildDirPath").orNull?.let {
    layout.buildDirectory.set(file(it))
}

repositories {
    mavenCentral()
    intellijPlatform { defaultRepositories() }
}

java {
    toolchain.languageVersion.set(JavaLanguageVersion.of(17))
}

intellijPlatform {
    pluginConfiguration {
        version.set(project.version.toString())
        ideaVersion {
            sinceBuild.set("262")
        }
    }
}

val intellijPlatformPath = providers.gradleProperty("intellijPlatformPath")
    .orElse(providers.environmentVariable("INTELLIJ_PLATFORM_PATH"))
val compilerJava = providers.gradleProperty("compilerJava")
val testJava = providers.gradleProperty("testJava")

dependencies {
    intellijPlatform {
        val localPlatformPath = intellijPlatformPath.orNull
        if (localPlatformPath != null) {
            local(localPlatformPath)
        } else {
            create("IU", "2026.1.1")
        }
    }
    implementation("org.apache.poi:poi:5.4.0")
    implementation("org.apache.poi:poi-ooxml:5.4.0")
    testImplementation("org.junit.jupiter:junit-jupiter:5.11.4")
}

tasks {
    withType<JavaCompile>().configureEach {
        options.encoding = "UTF-8"
        options.release.set(17)
        val compiler = compilerJava.orNull
        if (compiler != null) {
            options.isFork = true
            options.forkOptions.executable = compiler
        }
    }
    test {
        useJUnitPlatform()
    }
    register<Test>("unitTest") {
        group = "verification"
        description = "Runs pure JUnit tests without the IntelliJ sandbox class loader"
        testClassesDirs = sourceSets["test"].output.classesDirs
        classpath = sourceSets["test"].runtimeClasspath +
                configurations["intellijPlatformClasspath"]
        useJUnitPlatform()
        testJava.orNull?.let { executable = it }
        testLogging {
            events("passed", "failed", "skipped")
            exceptionFormat = org.gradle.api.tasks.testing.logging.TestExceptionFormat.FULL
        }
    }
    named("buildSearchableOptions") {
        enabled = false
    }
}
